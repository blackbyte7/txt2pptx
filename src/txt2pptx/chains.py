"""LLM calls, each returning a validated Pydantic model via native structured output."""

from __future__ import annotations

import json
import logging
from collections.abc import Sequence
from typing import Any, TypeVar

from langchain_core.language_models import BaseChatModel
from langchain_core.prompts import ChatPromptTemplate
from langchain_core.retrievers import BaseRetriever
from langchain_core.runnables import RunnableConfig
from pydantic import BaseModel, ValidationError

from txt2pptx.config import StructuredOutputMethod
from txt2pptx.draft import DraftOutline
from txt2pptx.llm import describe_provider_error
from txt2pptx.prompts import CODE_PROMPT, CODE_REVIEW_PROMPT, OUTLINE_PROMPT, REVIEW_PROMPT
from txt2pptx.schemas import (
    CodeSafetyReview,
    GeneratedCode,
    PresentationOutline,
    QualityReview,
    describe_validation_error,
)

logger = logging.getLogger(__name__)

T = TypeVar("T", bound=BaseModel)
_NO_CONTEXT = "(none)"
_ATTEMPTS = 2


class GenerationError(RuntimeError):
    """The LLM did not return a usable result."""


def _structured(
    llm: BaseChatModel,
    prompt: ChatPromptTemplate,
    schema: type[T],
    variables: dict[str, Any],
    config: RunnableConfig | None,
    method: StructuredOutputMethod,
) -> T:
    """Run *prompt* and return a validated *schema* instance.

    Malformed answers are requested once more. Truncated and refused answers are not: the same request would
    end the same way and be billed again.
    """
    if method == "function_calling":
        # Current Claude models reject forced tool calls, so the prompt has to ask for the call.
        prompt = prompt + f"Return the result by calling the `{schema.__name__}` tool exactly once."
    chain = prompt | llm.with_structured_output(schema, method=method, include_raw=True)
    problem = ""
    for attempt in range(1, _ATTEMPTS + 1):
        try:
            answer: Any = chain.invoke(variables, config=config)
        except Exception as exc:
            if type(exc).__name__ == "LengthFinishReasonError":  # raised by the OpenAI SDK itself
                raise GenerationError(_TRUNCATED) from exc
            raise GenerationError(describe_provider_error(exc)) from exc
        _raise_if_incomplete(answer["raw"])
        parsed, error = answer["parsed"], answer["parsing_error"]
        if parsed is not None and error is None:
            try:
                return parsed if isinstance(parsed, schema) else schema.model_validate(parsed)
            except ValidationError as exc:
                error = exc
        problem = _short_error(error)
        logger.warning("Attempt %d returned no valid %s: %s", attempt, schema.__name__, problem)
    raise GenerationError(f"The model returned no valid {schema.__name__}: {problem}")


_TRUNCATED = (
    "The model's answer was cut off by the output limit. Use fewer slides or raise LLM_MAX_TOKENS "
    "(the limit includes the model's thinking)."
)


def _raise_if_incomplete(raw: Any) -> None:
    meta = getattr(raw, "response_metadata", None) or {}
    reasons = {
        meta.get("stop_reason"),  # Anthropic
        meta.get("finish_reason"),  # OpenAI chat completions and compatible servers
        (meta.get("incomplete_details") or {}).get("reason"),  # OpenAI Responses API
    }
    if reasons & {"max_tokens", "length", "max_output_tokens", "model_context_window_exceeded"}:
        raise GenerationError(_TRUNCATED)
    content = getattr(raw, "content", None)
    refused = isinstance(content, list) and any(
        isinstance(block, dict) and block.get("type") == "refusal" for block in content
    )
    refused = refused or bool((getattr(raw, "additional_kwargs", None) or {}).get("refusal"))
    if refused or reasons & {"refusal", "content_filter"}:
        raise GenerationError("The model declined to process this content for safety reasons.")


def _short_error(error: BaseException | None) -> str:
    if error is None:
        return "the answer was empty or not in the requested format"
    if isinstance(error, ValidationError):
        return "; ".join(describe_validation_error(error, limit=2).splitlines())
    return " ".join(str(error).split())[:300]


def retrieve_context(retriever: BaseRetriever | None, query: str, max_chars: int = 6000) -> str:
    """Fetch reference snippets; failures degrade gracefully to no context."""
    if retriever is None:
        return _NO_CONTEXT
    try:
        docs = retriever.invoke(query)
    except Exception as exc:
        logger.warning("Context retrieval failed: %s", exc)
        return _NO_CONTEXT
    text = "\n\n---\n\n".join(d.page_content for d in docs)
    return text[:max_chars] or _NO_CONTEXT


def generate_outline(
    llm: BaseChatModel,
    content: str,
    *,
    style: str = "Professional",
    audience: str = "General audience",
    max_slides: int = 12,
    images: Sequence[str] = (),
    method: StructuredOutputMethod = "json_schema",
    config: RunnableConfig | None = None,
) -> PresentationOutline:
    draft = _structured(
        llm,
        OUTLINE_PROMPT,
        DraftOutline,
        {
            "content": content,
            "style": style,
            "audience": audience,
            "min_slides": min(max_slides, max(3, max_slides // 2)),
            "max_slides": max_slides,
            "images": "\n".join(f"- {name}" for name in images) or _NO_CONTEXT,
        },
        config,
        method,
    )
    try:
        return draft.to_outline(images)
    except ValueError as exc:
        raise GenerationError(f"The model returned an unusable outline: {_short_error(exc)}") from exc


def review_outline(
    llm: BaseChatModel,
    outline: PresentationOutline,
    *,
    audience: str = "General audience",
    time_limit_minutes: int | None = None,
    method: StructuredOutputMethod = "json_schema",
    config: RunnableConfig | None = None,
) -> QualityReview:
    return _structured(
        llm,
        REVIEW_PROMPT,
        QualityReview,
        {
            "outline": outline.model_dump_json(exclude_none=True),
            "audience": audience,
            "time_limit": f"{time_limit_minutes} minutes" if time_limit_minutes else "not specified",
        },
        config,
        method,
    )


def generate_code(
    llm: BaseChatModel,
    content: str,
    *,
    style: str,
    template_data: dict[str, Any],
    retriever: BaseRetriever | None = None,
    method: StructuredOutputMethod = "json_schema",
    config: RunnableConfig | None = None,
) -> GeneratedCode:
    # The query deliberately contains none of the user's text: it is sent to the embedding provider.
    context = retrieve_context(retriever, "python-pptx examples: slides, text frames, tables, charts, colors")
    return _structured(
        llm,
        CODE_PROMPT,
        GeneratedCode,
        {
            "content": content,
            "style": style,
            "template_json": json.dumps(template_data),
            "context": context,
        },
        config,
        method,
    )


def review_code(
    llm: BaseChatModel,
    code: str,
    *,
    method: StructuredOutputMethod = "json_schema",
    config: RunnableConfig | None = None,
) -> CodeSafetyReview:
    try:
        return _structured(llm, CODE_REVIEW_PROMPT, CodeSafetyReview, {"code": code}, config, method)
    except Exception as exc:  # fail closed
        logger.warning("Code review failed: %s", exc)
        return CodeSafetyReview(is_safe=False, warnings=[f"Code review failed: {exc}"], assessment="error")
