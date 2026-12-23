import io
import json
import sys

import pytest

from txt2pptx import cli
from txt2pptx.cli import main, mcp_main


@pytest.fixture
def cli_home(tmp_path, monkeypatch):
    monkeypatch.setenv("TXT2PPTX_HOME", str(tmp_path))
    monkeypatch.setenv("TXT2PPTX_LOG_DIR", "")
    monkeypatch.setenv("TXT2PPTX_DOCS_PATH", "")
    return tmp_path


def test_templates_command(cli_home, capsys):
    assert main(["templates"]) == 0
    out = capsys.readouterr().out
    assert "professional" in out and "dark" in out


def test_build_command_json(cli_home, sample_outline, capsys):
    outline = cli_home / "outline.json"
    outline.write_text(json.dumps(sample_outline), encoding="utf-8")
    assert main(["build", str(outline), "-t", "minimal", "-e", "html", "-n", "cli deck", "--json"]) == 0
    data = json.loads(capsys.readouterr().out)
    assert data["slide_count"] == 5
    assert data["pptx_path"].endswith(".pptx")
    assert "cli-deck_" in data["pptx_path"]


def test_generate_without_key_fails_cleanly(cli_home, capsys):
    src = cli_home / "in.txt"
    src.write_text("hello world")
    assert main(["generate", str(src)]) == 1
    assert "OPENAI_API_KEY" in capsys.readouterr().err


@pytest.fixture
def outline_file(cli_home, sample_outline):
    path = cli_home / "outline.json"
    path.write_text(json.dumps(sample_outline), encoding="utf-8")
    return path


@pytest.mark.parametrize("encoding", ["utf-8-sig", "utf-16"])
def test_outline_written_by_powershell(cli_home, sample_outline, encoding):
    """`... > outline.json` in Windows PowerShell adds a byte order mark or writes UTF-16."""
    path = cli_home / "o.json"
    path.write_text(json.dumps(sample_outline), encoding=encoding)
    assert main(["build", str(path)]) == 0


def test_build_from_stdin_to_a_chosen_file(cli_home, sample_outline, monkeypatch, capsys):
    raw = json.dumps(sample_outline).encode()
    monkeypatch.setattr(sys, "stdin", io.TextIOWrapper(io.BytesIO(raw), encoding="cp1252"))
    target = cli_home / "out" / "report v1.2"
    assert main(["build", "-", "-o", str(target), "-e", "html"]) == 0
    assert (cli_home / "out" / "report v1.2.pptx").is_file()
    assert (cli_home / "out" / "report v1.2.html").is_file()
    assert not list((cli_home / "exports").iterdir())  # moved, not copied
    assert "report v1.2.pptx" in capsys.readouterr().out


def test_customize_and_images(cli_home, sample_outline, capsys):
    from PIL import Image

    (cli_home / "pics").mkdir()
    Image.new("RGB", (20, 10)).save(cli_home / "pics" / "a.png")
    sample_outline["slides"][1]["content_elements"].append({"element_type": "image", "source": "a.png"})
    outline = cli_home / "o.json"
    outline.write_text(json.dumps(sample_outline), encoding="utf-8")
    overrides = cli_home / "brand.json"
    overrides.write_text('{"colors": {"accent1": "#FF5500"}}', encoding="utf-8")
    args = [
        "build",
        str(outline),
        "--images",
        str(cli_home / "pics"),
        "--customize",
        str(overrides),
        "--json",
    ]
    assert main(args) == 0
    result = json.loads(capsys.readouterr().out)
    assert result["template"] == "professional_custom" and result["warnings"] == []
    assert main(["build", str(outline), "--customize", '{"colors": {"accent1": "red"}}']) == 1
    assert main(["build", str(outline), "--images", "missing.png"]) == 1
    assert "missing.png" in capsys.readouterr().err


def test_exit_code_when_an_export_failed(outline_file, monkeypatch, capsys):
    """Regression: scripts could not tell that the PDF they asked for was missing."""
    from txt2pptx import exporters

    monkeypatch.setattr(exporters, "find_soffice", lambda: None)
    monkeypatch.setattr(exporters, "powerpoint_available", lambda: False)
    assert main(["build", str(outline_file), "-e", "pdf"]) == 3
    captured = capsys.readouterr()
    assert ".pptx" in captured.out and "pdf export failed" in captured.err


def test_invalid_outline_messages(cli_home, capsys):
    path = cli_home / "o.json"
    path.write_text("{oops")
    assert main(["build", str(path)]) == 2
    assert "not valid JSON" in capsys.readouterr().err
    path.write_text('{"slides": [{"subtitle": "x"}]}')
    assert main(["build", str(path)]) == 1
    err = capsys.readouterr().err
    assert "slides.0.title: Field required" in err and "pydantic.dev" not in err


def test_invalid_configuration(cli_home, monkeypatch, capsys):
    monkeypatch.setenv("TXT2PPTX_MAX_SLIDES", "many")
    assert main(["templates"]) == 2
    assert "TXT2PPTX_MAX_SLIDES" in capsys.readouterr().err
    assert mcp_main([]) == 2
    assert "TXT2PPTX_MAX_SLIDES" in capsys.readouterr().err


def test_output_survives_limited_code_pages(cli_home, sample_outline, monkeypatch):
    """Redirected output on Windows uses the ANSI code page, which used to crash on such titles."""
    sample_outline["slides"][1]["title"] = "\u65e5\u672c\u8a9e " * 12
    path = cli_home / "o.json"
    path.write_text(json.dumps(sample_outline), encoding="utf-8")
    out = io.TextIOWrapper(io.BytesIO(), encoding="cp1252")
    monkeypatch.setattr(sys, "stdout", out)
    sample = ["build", str(path), "-n", "x"]
    assert main(sample) == 0
    assert main([*sample, "--json"]) == 0


def test_generate_prints_review_usage_and_saves_outline(cli_home, monkeypatch, capsys, draft):
    from tests.stub_provider import stub_provider

    source = cli_home / "in.md"
    source.write_text("# Testing")
    monkeypatch.setenv("LLM_MAX_RETRIES", "0")
    with stub_provider() as stub:
        stub.answer = draft.model_dump_json()
        monkeypatch.setenv("OPENAI_BASE_URL", stub.url + "/v1")
        outline = cli_home / "saved.json"
        assert main(["generate", str(source), "--save-outline", str(outline), "--no-rag"]) == 0
    captured = capsys.readouterr()
    assert "100 input + 50 output tokens" in captured.out
    assert json.loads(outline.read_text(encoding="utf-8"))["slides"][0]["slide_type"] == "title"
    assert main(["build", str(outline)]) == 0


def test_review_is_printed(cli_home, monkeypatch, capsys, draft, fake_llm_factory):
    """Regression: `--review` was paid for but never shown."""
    from tests.test_chains_and_pipeline import REVIEW
    from txt2pptx import pipeline
    from txt2pptx.draft import DraftOutline
    from txt2pptx.schemas import QualityReview

    fake = fake_llm_factory({DraftOutline: draft, QualityReview: REVIEW})
    monkeypatch.setattr(pipeline, "create_chat_model", lambda *a, **k: fake)
    source = cli_home / "in.md"
    source.write_text("# Testing")
    assert main(["generate", str(source), "-p", "openai", "--review"]) == 0
    out = capsys.readouterr().out
    assert "88/100" in out and "shorten slide 2" in out


def test_export_command(outline_file, cli_home, capsys):
    assert main(["build", str(outline_file), "-o", str(cli_home / "mine.pptx")]) == 0
    assert main(["export", str(cli_home / "mine.pptx"), "-e", "html", "--json"]) == 0
    out = capsys.readouterr().out
    assert json.loads(out[out.index("{") :])["exports"]["html"][0].endswith("mine.html")
    assert main(["export", str(outline_file), "-e", "html"]) == 2


def test_schema_command(capsys):
    assert main(["schema"]) == 0
    assert "slides" in json.loads(capsys.readouterr().out)["properties"]


def test_unexpected_errors_are_short(outline_file, monkeypatch, capsys):
    from txt2pptx.pipeline import PresentationService

    def fail(*_, **__):
        raise RuntimeError("disk on fire")

    monkeypatch.setattr(PresentationService, "build", fail)
    assert main(["build", str(outline_file)]) == 1
    err = capsys.readouterr().err
    assert err.strip() == "error: disk on fire"
    assert main(["build", str(outline_file), "--verbose"]) == 1
    assert "Traceback" in capsys.readouterr().err


@pytest.mark.parametrize(("command", "module"), [("ui", "txt2pptx.ui"), ("mcp", "txt2pptx.mcp_server")])
def test_missing_extras_are_explained(cli_home, monkeypatch, capsys, command, module):
    monkeypatch.setitem(sys.modules, module, None)  # makes `import` fail
    assert main([command]) == cli.EXIT_USAGE
    assert f"txt2pptx[{command}]" in capsys.readouterr().err
