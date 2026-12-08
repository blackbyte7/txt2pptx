"""MCP server tests using the SDK's in-process client."""

import base64

import pytest
from mcp import Client
from pydantic import SecretStr

from txt2pptx import pipeline as pipeline_module
from txt2pptx.mcp_server import _transport_security, create_server
from txt2pptx.pipeline import PresentationService
from txt2pptx.schemas import PresentationOutline

pytestmark = pytest.mark.anyio


async def test_tools_listed_without_llm_tool(service):
    async with Client(create_server(service)) as client:
        tools = {t.name: t for t in (await client.list_tools()).tools}
    assert set(tools) == {"list_templates", "create_presentation", "analyze_outline", "export_presentation"}
    assert tools["list_templates"].annotations.read_only_hint is True
    assert "outline" in tools["create_presentation"].input_schema["properties"]


async def test_llm_tool_registered_when_key_configured(settings):
    settings.anthropic_api_key = SecretStr("ak-test")
    async with Client(create_server(PresentationService(settings))) as client:
        names = {t.name for t in (await client.list_tools()).tools}
    assert "generate_presentation" in names


async def test_create_presentation_and_read_resource(service, sample_outline):
    async with Client(create_server(service)) as client:
        result = await client.call_tool(
            "create_presentation",
            {"outline": sample_outline, "template": "creative", "export_formats": ["html"]},
        )
        assert not result.is_error, result.content
        data = result.structured_content
        assert data["slide_count"] == 5
        assert data["template"] == "creative"
        assert data["exports"]["html"]
        resource = await client.read_resource(data["resource_uri"])
    blob = resource.contents[0].blob
    assert base64.b64decode(blob)[:2] == b"PK"  # .pptx is a zip


async def test_create_presentation_errors(service, sample_outline):
    async with Client(create_server(service)) as client:
        bad_template = await client.call_tool(
            "create_presentation", {"outline": sample_outline, "template": "x"}
        )
        bad_outline = await client.call_tool("create_presentation", {"outline": {"slides": []}})
    assert bad_template.is_error and "Unknown template" in bad_template.content[0].text
    assert bad_outline.is_error


async def test_list_templates_and_analyze(service, sample_outline):
    async with Client(create_server(service)) as client:
        templates = await client.call_tool("list_templates", {})
        sample_outline["slides"].pop(0)
        analysis = await client.call_tool("analyze_outline", {"outline": sample_outline})
    names = {t["name"] for t in templates.structured_content["result"]}
    assert {"professional", "dark"} <= names
    assert any("title slide" in s for s in analysis.structured_content["suggestions"])


async def test_export_presentation_rejects_foreign_files(service, tmp_path):
    outside = tmp_path / "elsewhere.pptx"
    outside.write_bytes(b"PK")
    async with Client(create_server(service)) as client:
        result = await client.call_tool("export_presentation", {"file": str(outside), "formats": ["html"]})
    assert result.is_error


async def test_schema_and_template_resources(service):
    async with Client(create_server(service)) as client:
        schema = await client.read_resource("txt2pptx://schema/outline")
        template = await client.read_resource("txt2pptx://templates/dark")
        prompts = await client.list_prompts()
    assert '"slides"' in schema.contents[0].text
    assert '"#111827"' in template.contents[0].text
    assert [p.name for p in prompts.prompts] == ["create_deck"]


async def test_generate_presentation_tool(settings, monkeypatch, fake_llm_factory, sample_outline):
    settings.openai_api_key = SecretStr("sk-test")
    fake = fake_llm_factory({PresentationOutline: PresentationOutline.model_validate(sample_outline)})
    monkeypatch.setattr(pipeline_module, "create_chat_model", lambda *a, **k: fake)
    async with Client(create_server(PresentationService(settings))) as client:
        result = await client.call_tool(
            "generate_presentation", {"content": "Notes about AI testing", "max_slides": 5}
        )
    assert not result.is_error, result.content
    assert result.structured_content["slide_count"] == 5


def test_transport_security(settings):
    assert _transport_security(settings, "127.0.0.1") is None
    sec = _transport_security(settings, "0.0.0.0")
    assert sec.enable_dns_rebinding_protection and "localhost:*" in sec.allowed_hosts
    settings.mcp_allowed_hosts = ["decks.example.com"]
    assert "decks.example.com" in _transport_security(settings, "0.0.0.0").allowed_hosts
    settings.mcp_allowed_hosts = ["*"]
    assert _transport_security(settings, "0.0.0.0").enable_dns_rebinding_protection is False


# ---------------------------------------------------------------------------- HTTP authentication --

import json  # noqa: E402
import os  # noqa: E402
import socket  # noqa: E402
import subprocess  # noqa: E402
import sys  # noqa: E402
import time  # noqa: E402
from pathlib import Path  # noqa: E402

import httpx2  # noqa: E402
from mcp.client.streamable_http import streamable_http_client  # noqa: E402
from pydantic import ValidationError  # noqa: E402

from txt2pptx.config import Settings  # noqa: E402
from txt2pptx.mcp_server import BearerTokenMiddleware, InsecureBindError, build_http_app, main  # noqa: E402

TOKEN = "t" * 40


async def _call_asgi(app, headers=(), scope_type="http"):
    sent, called = [], []

    async def inner(scope, receive, send):
        called.append(scope["type"])

    async def receive():
        return {"type": "http.request"}

    async def send(message):
        sent.append(message)

    scope = {"type": scope_type, "headers": [(k.encode(), v.encode()) for k, v in headers]}
    await BearerTokenMiddleware(inner, TOKEN)(scope, receive, send)
    return called, sent


@pytest.mark.parametrize(
    "headers",
    [
        (),
        [("authorization", "Bearer wrong")],
        [("authorization", TOKEN)],
        [("authorization", f"Basic {TOKEN}")],
    ],
)
async def test_middleware_rejects_missing_or_wrong_token(headers):
    called, sent = await _call_asgi(None, headers)
    assert called == []
    assert sent[0]["status"] == 401
    assert (b"www-authenticate", b'Bearer realm="txt2pptx"') in sent[0]["headers"]


async def test_middleware_accepts_token_and_passes_lifespan():
    assert (await _call_asgi(None, [("authorization", f"Bearer {TOKEN}")]))[0] == ["http"]
    assert (await _call_asgi(None, scope_type="lifespan"))[0] == ["lifespan"]


def test_token_must_be_long():
    with pytest.raises(ValidationError):
        Settings(mcp_auth_token="short")


def test_public_bind_requires_token_or_explicit_opt_out(settings, service):
    server = create_server(service)
    with pytest.raises(InsecureBindError, match="TXT2PPTX_MCP_AUTH_TOKEN"):
        build_http_app(server, settings, "0.0.0.0")
    assert not isinstance(build_http_app(server, settings, "127.0.0.1"), BearerTokenMiddleware)
    settings.mcp_allow_unauthenticated = True
    assert not isinstance(build_http_app(server, settings, "0.0.0.0"), BearerTokenMiddleware)
    settings.mcp_auth_token = SecretStr(TOKEN)
    assert isinstance(build_http_app(server, settings, "0.0.0.0"), BearerTokenMiddleware)
    assert isinstance(build_http_app(server, settings, "127.0.0.1"), BearerTokenMiddleware)


def test_main_refuses_public_bind_without_token(monkeypatch, tmp_path):
    monkeypatch.setenv("TXT2PPTX_HOME", str(tmp_path))
    monkeypatch.setenv("TXT2PPTX_LOG_DIR", "")
    with pytest.raises(SystemExit) as exc:
        main(["--transport", "streamable-http", "--host", "0.0.0.0"])
    assert exc.value.code == 2


@pytest.fixture
def http_server(tmp_path):
    with socket.socket() as s:
        s.bind(("127.0.0.1", 0))
        port = s.getsockname()[1]
    exe = Path(sys.executable).with_name("txt2pptx-mcp" + (".exe" if os.name == "nt" else ""))
    env = {
        **os.environ,
        "TXT2PPTX_HOME": str(tmp_path),
        "TXT2PPTX_MCP_AUTH_TOKEN": TOKEN,
        "TXT2PPTX_LOG_DIR": "",
    }
    env.pop("OPENAI_API_KEY", None)
    env.pop("ANTHROPIC_API_KEY", None)
    proc = subprocess.Popen(
        [str(exe), "--transport", "streamable-http", "--port", str(port)],
        env=env,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.PIPE,
    )
    url = f"http://127.0.0.1:{port}/mcp"
    deadline = time.time() + 60
    while time.time() < deadline:
        try:
            with socket.create_connection(("127.0.0.1", port), timeout=1):
                break
        except OSError:
            time.sleep(0.3)
    else:
        proc.kill()
        pytest.fail("MCP HTTP server did not start: " + proc.stderr.read().decode(errors="replace"))
    yield url
    proc.terminate()
    proc.wait(timeout=20)


async def test_http_server_end_to_end_with_token(http_server):
    async with httpx2.AsyncClient() as anonymous:
        response = await anonymous.post(
            http_server,
            json={"jsonrpc": "2.0", "id": 1, "method": "tools/list"},
            headers={"accept": "application/json, text/event-stream"},
        )
    assert response.status_code == 401
    assert json.loads(response.text)["error"] == "unauthorized"

    authed = httpx2.AsyncClient(headers={"Authorization": f"Bearer {TOKEN}"})
    async with Client(streamable_http_client(http_server, http_client=authed)) as client:
        names = {t.name for t in (await client.list_tools()).tools}
    assert "create_presentation" in names


async def test_oversized_outline_rejected(service):
    huge = {"slides": [{"title": "t"}] * 500}
    async with Client(create_server(service)) as client:
        result = await client.call_tool("create_presentation", {"outline": huge})
    assert result.is_error
