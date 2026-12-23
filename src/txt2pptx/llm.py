"""Chat-model factory and provider error messages."""

from __future__ import annotations

import logging
from typing import Any

from langchain_core.language_models import BaseChatModel
from pydantic import SecretStr

from txt2pptx.config import LLMProvider, Settings

logger = logging.getLogger(__name__)

_KEY_VARIABLES: dict[str, str] = {"openai": "OPENAI_API_KEY", "anthropic": "ANTHROPIC_API_KEY"}


class MissingAPIKeyError(ValueError):
    """Raised when no API key is available for the requested provider."""


def resolve_provider(settings: Settings, provider: str | None) -> LLMProvider:
    chosen = (provider or settings.default_provider() or "").lower()
    if chosen == "openai":
        return "openai"
    if chosen == "anthropic":
        return "anthropic"
    raise MissingAPIKeyError(
        "No LLM provider configured. Set OPENAI_API_KEY or ANTHROPIC_API_KEY, or pass an API key."
    )


def create_chat_model(
    settings: Settings,
    provider: str | None = None,
    api_key: str | None = None,
    model: str | None = None,
) -> BaseChatModel:
    """Build a LangChain chat model for *provider* (``openai`` or ``anthropic``).

    Responses are streamed: a long outline takes minutes, and a silent connection would run into timeouts of
    the client or of proxies in between.
    """
    chosen = resolve_provider(settings, provider)
    base_url = settings.openai_base_url if chosen == "openai" else None
    key = (api_key or "").strip() or settings.api_key_for(chosen) or ("not-needed" if base_url else None)
    if not key:
        raise MissingAPIKeyError(f"No API key for {chosen}. Set {_KEY_VARIABLES[chosen]} or enter a key.")

    common: dict[str, Any] = {
        "api_key": SecretStr(key),
        "max_tokens": settings.llm_max_tokens,
        "max_retries": settings.llm_max_retries,
        "timeout": settings.llm_timeout_seconds,
        "streaming": True,
        "stream_usage": True,
    }
    if settings.llm_temperature is not None:
        common["temperature"] = settings.llm_temperature

    if chosen == "openai":
        from langchain_openai import ChatOpenAI

        name = model or settings.openai_model
        if base_url:
            common["base_url"] = base_url
        else:
            common["store"] = False  # the Responses API would otherwise keep documents for 30 days
        logger.info("Using OpenAI%s model %s", "-compatible" if base_url else "", name)
        return ChatOpenAI(model=name, **common)

    from langchain_anthropic import ChatAnthropic

    name = model or settings.anthropic_model
    logger.info("Using Anthropic model %s", name)
    return ChatAnthropic(model_name=name, **common)


def describe_provider_error(exc: BaseException) -> str:
    """A short, actionable message for errors raised by the provider SDKs."""
    status = _status_code(exc)
    detail = " ".join(str(exc).split())[:300]
    if status in (401, 403):
        return f"The AI provider rejected the API key (HTTP {status}). Check the key and its permissions."
    if status == 404:
        return f"The AI provider does not know this model or endpoint (HTTP 404): {detail}"
    if status == 413:
        return "The document is too long for the AI provider (HTTP 413). Lower TXT2PPTX_MAX_INPUT_CHARS."
    if status == 429:
        return f"The AI provider's rate limit or quota is exhausted (HTTP 429). Try again later. {detail}"
    if status is not None and status >= 500:
        return f"The AI provider is temporarily unavailable (HTTP {status}). Try again later."
    if status is not None:
        return f"The AI provider rejected the request (HTTP {status}): {detail}"
    name = type(exc).__name__
    if "Timeout" in name:
        return "The AI provider did not answer in time. Try again or raise LLM_TIMEOUT_SECONDS."
    if "Connection" in name:
        return "Could not reach the AI provider. Check the network connection and base URL."
    return f"The AI request failed ({name}): {detail}"


def _status_code(exc: BaseException | None) -> int | None:
    seen: set[int] = set()
    while exc is not None and id(exc) not in seen:
        seen.add(id(exc))
        status = getattr(exc, "status_code", None)
        if isinstance(status, int):
            return status
        exc = exc.__cause__ or exc.__context__
    return None
