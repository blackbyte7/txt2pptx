"""What actually goes over the wire, using the real LangChain and provider SDKs against a local stub."""

import json

import pytest
from pydantic import SecretStr

from tests.stub_provider import stub_provider
from txt2pptx.chains import GenerationError
from txt2pptx.pipeline import GenerationOptions, PresentationService


@pytest.fixture
def stub(draft):
    with stub_provider() as provider:
        provider.answer = draft.model_dump_json()
        yield provider


@pytest.fixture
def anthropic_service(settings, stub, monkeypatch):
    monkeypatch.setenv("ANTHROPIC_BASE_URL", stub.url)
    settings.anthropic_api_key = SecretStr("ak-test")
    settings.llm_max_retries = 0
    return PresentationService(settings)


@pytest.fixture
def openai_service(settings, stub, monkeypatch):
    # Set through the environment only, so that the app believes it talks to OpenAI itself.
    monkeypatch.setenv("OPENAI_BASE_URL", stub.url + "/v1")
    settings.openai_api_key = SecretStr("sk-test")
    settings.llm_max_retries = 0
    return PresentationService(settings)


def _generate(service, **options):
    return service.generate("Source text about testing", GenerationOptions(**options))


def test_anthropic_request(anthropic_service, stub):
    result = _generate(anthropic_service)
    assert result.slide_count == 4
    assert (result.usage.input_tokens, result.usage.output_tokens) == (100, 50)
    ((path, body),) = stub.requests
    assert path.startswith("/v1/messages")
    assert body["stream"] is True
    assert body["model"] == "claude-sonnet-5-6" and body["max_tokens"] == 32_000
    # Forced tool calls and sampling parameters are rejected by current models.
    assert "tool_choice" not in body and "tools" not in body and "temperature" not in body
    schema = body["output_config"]["format"]
    assert schema["type"] == "json_schema" and "slides" in json.dumps(schema)


def test_openai_request(openai_service, stub):
    result = _generate(openai_service)
    assert result.slide_count == 4
    assert result.usage.input_tokens == 100
    ((path, body),) = stub.requests
    assert body["stream"] is True and body["store"] is False
    assert body["model"] == "gpt-6.3-astra" and "temperature" not in body
    text_format = body["text"]["format"] if path.endswith("/responses") else body["response_format"]
    assert text_format["type"] == "json_schema" and '"strict": true' in json.dumps(text_format)


def test_openai_compatible_endpoint_needs_no_key(settings, stub):
    settings.openai_base_url = stub.url + "/v1"
    settings.openai_model = "local-model"
    result = _generate(PresentationService(settings))
    assert result.slide_count == 4
    ((path, body),) = stub.requests
    assert path == "/v1/chat/completions" and body["model"] == "local-model"
    assert "store" not in body  # unknown to most compatible servers


@pytest.mark.parametrize("provider", ["anthropic", "openai"])
def test_truncated_answer_is_explained(provider, stub, request):
    service = request.getfixturevalue(f"{provider}_service")
    stub.answer = stub.answer[:100]
    stub.stop_reason = "max_tokens"
    with pytest.raises(GenerationError, match="LLM_MAX_TOKENS"):
        _generate(service)
    assert len(stub.requests) == 1  # repeating it would be billed and end the same way


@pytest.mark.parametrize("reason", ["schema_enforcement_failed", "end_turn"])
def test_answer_that_is_not_valid_is_requested_again(anthropic_service, stub, reason):
    stub.answer, stub.stop_reason = '{"title": "x"', reason
    with pytest.raises(GenerationError, match="no valid DraftOutline"):
        _generate(anthropic_service)
    assert len(stub.requests) == 2


@pytest.mark.parametrize(
    ("status", "message"),
    [
        (401, "rejected the API key"),
        (404, "does not know this model"),
        (429, "rate limit"),
        (529, "unavailable"),
    ],
)
@pytest.mark.parametrize("provider", ["anthropic", "openai"])
def test_provider_errors_are_readable(provider, status, message, stub, request):
    stub.status = status
    with pytest.raises(GenerationError, match=message):
        _generate(request.getfixturevalue(f"{provider}_service"))


def test_unreachable_provider(settings):
    settings.openai_base_url = "http://127.0.0.1:9/v1"
    settings.llm_max_retries = 0
    with pytest.raises(GenerationError, match="Could not reach"):
        _generate(PresentationService(settings))
