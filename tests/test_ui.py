"""Web UI tests. The live tests start Gradio on a free port and talk to it over HTTP."""

import json
from pathlib import Path

import pytest
from PIL import Image
from pydantic import SecretStr

gr = pytest.importorskip("gradio")

from gradio_client import Client, handle_file  # noqa: E402

from tests.helpers import free_port  # noqa: E402
from txt2pptx import pipeline  # noqa: E402
from txt2pptx.config import ConfigurationError  # noqa: E402
from txt2pptx.draft import DraftOutline  # noqa: E402
from txt2pptx.schemas import QualityReview  # noqa: E402
from txt2pptx.ui import _parse_overrides, create_app, launch  # noqa: E402


def _handler(app, name):
    return next(f.fn for f in app.fns.values() if getattr(f.fn, "__name__", "") == name)


def test_ui_builds(service):
    app = create_app(service)
    assert isinstance(app, gr.Blocks)
    assert app.analytics_enabled is False
    assert app.delete_cache is not None  # otherwise uploads and downloads pile up in the temp directory


def test_parse_overrides():
    assert _parse_overrides(' {"colors": {"accent1": "#000000"}} ') == {"colors": {"accent1": "#000000"}}
    assert _parse_overrides("") is None
    for bad in ("[1, 2]", "{"):
        with pytest.raises(gr.Error):
            _parse_overrides(bad)


def test_rebuild_returns_copies_that_are_cleaned_up(service, sample_outline):
    rebuild = _handler(create_app(service), "rebuild")
    steps = rebuild(json.dumps(sample_outline), "dark", ["html"], "", None)
    files, summary = next(steps)
    paths = [Path(f) for f in files]
    assert {p.suffix for p in paths} == {".pptx", ".html"}
    assert all(p.is_file() and not p.is_relative_to(service.output_dir) for p in paths)
    assert "5 slides" in summary
    assert list(steps) == []
    assert not any(p.exists() for p in paths)


@pytest.mark.parametrize(
    ("outline", "message"),
    [
        ("", "outline first"),
        ("{", "not valid JSON"),
        ('{"slides": []}', "slides: List should have at least 1 item"),
        ("x" * 2_000_001, "too large"),
    ],
)
def test_rebuild_errors_are_readable(service, outline, message):
    rebuild = _handler(create_app(service), "rebuild")
    with pytest.raises(gr.Error) as exc:
        next(rebuild(outline, "dark", [], "", None))
    assert message in exc.value.message


def test_generate(service, monkeypatch, fake_llm_factory, draft):
    from tests.test_chains_and_pipeline import REVIEW

    fake = fake_llm_factory({DraftOutline: draft, QualityReview: REVIEW})
    monkeypatch.setattr(pipeline, "create_chat_model", lambda *a, **k: fake)
    generate = _handler(create_app(service), "generate")
    common = ("Technical", "", "minimal", "anthropic", "key", "", 5)
    steps = generate(None, "Some notes", *common, [], True, True, False, "", None, lambda *a, **k: None)
    files, summary, outline = next(steps)
    assert len(files) == 1 and "4 slides" in summary
    assert "88/100" in summary and "Add a photo" in summary  # the whole review, not only the score
    assert outline["slides"][0]["title"] == "AI Testing in Practice"
    steps.close()
    with pytest.raises(gr.Error, match="paste some text"):
        next(generate(None, " ", *common, [], True, False, False, "", None))


@pytest.mark.parametrize(("host", "auth"), [("127.0.0.1", None), ("0.0.0.0", "me:pw:with:colons")])
def test_launch_configuration(settings, monkeypatch, host, auth):
    seen = {}
    monkeypatch.setattr(gr.Blocks, "launch", lambda self, **kwargs: seen.update(kwargs))
    settings.ui_auth = SecretStr(auth) if auth else None
    launch(settings, host=host, port=0)
    assert seen["server_name"] == host and seen["server_port"] == 0
    assert seen["auth"] == (("me", "pw:with:colons") if auth else None)
    assert "allowed_paths" not in seen  # would expose the output directory
    settings.ui_auth = SecretStr("no-colon")
    with pytest.raises(ConfigurationError, match="user:password"):
        launch(settings)


def test_unexpected_errors_do_not_leak_details(service, sample_outline, monkeypatch):
    def fail(*_, **__):
        raise RuntimeError("/srv/secret/path")

    monkeypatch.setattr(service, "build", fail)
    with pytest.raises(gr.Error) as exc:
        next(_handler(create_app(service), "rebuild")(json.dumps(sample_outline), "dark", [], "", None))
    assert "secret" not in exc.value.message


@pytest.fixture
def live(service, monkeypatch):
    """The real app, with its (normally private) functions callable by a client."""
    monkeypatch.setattr(gr.Button, "click", _public(gr.Button.click))
    app = create_app(service)
    _, url, _ = app.launch(
        prevent_thread_lock=True, server_name="127.0.0.1", server_port=free_port(), quiet=True
    )
    yield app, url
    app.close()


def _public(click):
    def wrapper(*args, **kwargs):
        name = getattr(args[1], "__name__", "")
        extra = {"api_name": name, "api_visibility": "public"} if name in {"rebuild", "generate"} else {}
        return click(*args, **{**kwargs, **extra})

    return wrapper


def test_live_rebuild_with_uploaded_image(live, service, sample_outline, tmp_path):
    import httpx2

    _, url = live
    photo = tmp_path / "team.png"
    Image.new("RGB", (40, 20), "red").save(photo)
    sample_outline["slides"][1]["content_elements"].append({"element_type": "image", "source": "team.png"})
    client = Client(url, verbose=False, download_files=str(tmp_path / "dl"))
    files, summary = client.predict(
        json.dumps(sample_outline), "minimal", [], "", [handle_file(photo)], api_name="/rebuild"
    )
    assert Path(files[0]).read_bytes()[:2] == b"PK"
    assert "not found" not in summary

    # Regression: everything in the output directory could be downloaded by anyone who knew or guessed a name.
    private = service.output_dir / "private.txt"
    private.write_text("TOP SECRET")
    deck = next(service.output_dir.glob("*.pptx"))
    for path in (private, deck):
        response = httpx2.get(f"{url}gradio_api/file={path}")
        assert response.status_code == 403 and "TOP SECRET" not in response.text
