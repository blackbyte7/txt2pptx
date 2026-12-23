# txt2pptx

[![CI](https://github.com/blackbyte7/txt2pptx/actions/workflows/ci.yml/badge.svg)](https://github.com/blackbyte7/txt2pptx/actions/workflows/ci.yml)
[![Python](https://img.shields.io/badge/python-3.11%E2%80%933.15-blue.svg)](pyproject.toml)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)
[![MCP](https://img.shields.io/badge/MCP-server-8A2BE2.svg)](#mcp-server)

**Turn notes and documents into PowerPoint decks you can keep editing.** Use the web UI, the command line, or any AI
assistant through the MCP server.

![Six slides of a sample deck: column chart, stacked chart, picture, doughnut chart, table and line chart](docs/images/deck.png)

<sub>Slides from [`examples/bike-sharing.json`](examples/bike-sharing.json) in the `professional` template. You can
[build this deck yourself](#quick-start) without an API key.</sub>

**[Quick start](#quick-start)** · **[Web UI](#web-ui)** · **[Templates](#templates)** · **[Command line](#command-line)** ·
**[MCP server](#mcp-server)** · **[Docker](#docker)** · **[Configuration](#configuration)** · **[Security](#security-and-privacy)**

## How it works

1. **You bring the content:** `.txt`, `.md`, `.csv`, `.pdf`, `.docx`, `.pptx`, `.html`, or pasted text, plus pictures if
   you have some.
2. **An AI model writes an outline:** slide titles, bullets, tables, charts, pictures and speaker notes. Use OpenAI,
   Anthropic, or a local model through any OpenAI-compatible server such as Ollama.
3. **txt2pptx draws the slides.** This step uses no AI, so the same outline always gives the same deck. You can edit the
   outline and rebuild without another AI call.

## Features

- **Everything stays editable.** Charts are real PowerPoint charts, tables are real tables, and colors and fonts live in
  the theme, so *Design > Variants* works.
- **Content fits the slide.** Text shrinks within limits, and long tables continue on the next slide.
- **Eight chart types:** column, bar, stacked column, stacked bar, line, area, pie and doughnut.
- **Your pictures,** scaled without distortion and with alt text.
- **Your company's design.** Drop a `.potx` into a folder, and decks use its logo, layouts, colors and fonts.
- **Exports** to PDF, PNG and an HTML handout.
- **Content checks** for overloaded or empty slides, plus an optional review by the AI model.

## Quick start

You need Python 3.11 or newer. [uv](https://docs.astral.sh/uv/) is recommended.

```bash
git clone https://github.com/blackbyte7/txt2pptx.git
cd txt2pptx
uv sync --all-extras          # or: pip install -e ".[all]"
```

**Try it without an API key.** This builds the deck shown above:

```bash
uv run txt2pptx build examples/bike-sharing.json --images examples/images -o bikes.pptx
```

**Create decks from your own text.** Add `OPENAI_API_KEY`, `ANTHROPIC_API_KEY` or `OPENAI_BASE_URL` to `.env`, then start
the web UI or use the command line:

```bash
cp .env.example .env
uv run txt2pptx ui                                                                # http://127.0.0.1:7860
uv run txt2pptx generate examples/bike-sharing.md --images examples/images        # the notes behind the sample deck
```

PDF and PNG export need [LibreOffice](https://www.libreoffice.org/) (`soffice` on your PATH), or Microsoft PowerPoint on
Windows. The [Docker image](#docker) includes LibreOffice. HTML export always works.

To install less, pick the extras you need: `ui` (web UI), `mcp` (MCP server) or `all`. The command line needs neither.

## Web UI

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/images/web-ui-dark.png">
  <img alt="Web UI with an uploaded document and options on the left, and the finished PowerPoint and PDF files on the right" src="docs/images/web-ui-light.png">
</picture>

Upload a document or paste text, choose a template, tone and audience, and download the deck. The outline appears below the
result. You can change it there and rebuild the deck without the AI.

## Templates

![The four built-in templates professional, creative, minimal and dark](docs/images/templates.png)

Choose one with `-t dark` on the command line, or in the web UI. Single values can be changed per deck, for example with
`--customize '{"colors": {"accent1": "#FF5500"}}'`.

### Your company's PowerPoint template

![Three slides in the design of a made-up company, with its logo, colors and fonts](docs/images/company-master.png)

Put the company's `.potx` (or any `.pptx`) into a folder and point `TXT2PPTX_TEMPLATES_DIR` at it. `acme.potx` becomes the
template `acme` in the web UI, on the command line (`-t acme`) and in the MCP server. The file is read when txt2pptx starts.

- Text goes into the master's placeholders and keeps their position, font, size, color and bullets. Only text that
  is too long is made smaller. Charts, tables and pictures take the place of a content placeholder.
- Sample slides in the file are not copied into your decks.
- Slide numbers appear where the layout has a field for them. The accent bar of the built-in templates is left out,
  and so are footer and date.
- The file may be as large as an upload (`TXT2PPTX_MAX_UPLOAD_MB`). Files with macros are not accepted.

<details>
<summary><b>Which layouts are used, and how to choose them yourself</b></summary>

txt2pptx needs a layout for each kind of slide: `title_slide`, `title_content`, `section_header`, `two_content`,
`comparison`, `title_only` and `blank`. It recognizes them by PowerPoint's layout type, then by name (English, German,
French, Spanish), then by their placeholders. If the file has several slide masters, it looks at the first one. If a
kind is missing, the closest layout is used and the result contains a warning. To choose yourself, add a JSON file with
the same name (`acme.json`):

```json
{
  "description": "Acme corporate design",
  "layouts": {"section_header": "Chapter blue", "two_content": 7}
}
```

Layouts are given by the name shown in PowerPoint, or by their position (starting at 0) if a name occurs twice. The
file can also contain `colors` and `font`, which then change the master's theme. Colors and fonts that a layout sets
directly instead of using the theme may not follow. The slide size always comes from the PowerPoint file.

</details>

### Your own JSON template

A template can also be a JSON file with a name, description, `aspect_ratio` (`16:9`/`4:3`), `colors` (`background`, `text`,
`title`, `accent1`–`accent6`, `text_light`, `surface`, `surface_alt`, `on_accent`), and `font.heading` / `font.body` (`name`,
`size`, `bold`, `italic`). Put it into the same folder. A file named like a built-in template replaces that template.
See [`src/txt2pptx/builtin_templates`](src/txt2pptx/builtin_templates) for examples.

## Command line

```bash
txt2pptx generate report.pdf -t dark -e pdf --max-slides 10             # document -> deck and PDF
cat notes.md | txt2pptx generate - -p anthropic --review                # from stdin, with a review by the AI
txt2pptx generate report.docx --save-outline outline.json               # keep the outline for later edits
txt2pptx build outline.json -t minimal -o review.pptx                   # outline -> deck, no AI
txt2pptx build outline.json --images photos/ --customize brand.json     # own pictures and brand colors
txt2pptx export review.pptx -e pdf -e images                            # convert an existing .pptx
txt2pptx templates                                                      # list templates
txt2pptx schema                                                         # JSON schema of the outline format
txt2pptx ui --port 7860                                                 # web UI
txt2pptx mcp                                                            # MCP server (stdio)
```

Without `-o`, decks go to the `exports/` folder, where files older than 72 hours are deleted (see
[Configuration](#configuration)). Results go to stdout, everything else to stderr. Add `--json` for machine-readable output
and `--verbose` for log messages.

| Exit code | Meaning |
|---|---|
| `0` | Success |
| `1` | Failure |
| `2` | Wrong usage or configuration |
| `3` | Deck created, but a requested export failed |

## MCP server

The MCP server exposes txt2pptx to Claude Desktop, Claude Code, IDE assistants, and any other MCP client.

| Tool | What it does |
|---|---|
| `create_presentation` | Renders a `PresentationOutline` (written by the assistant) to `.pptx`, with optional PDF/PNG/HTML exports. No LLM call on the server. |
| `list_templates` | Lists the visual templates with their colors |
| `list_images` | Lists the pictures in the server's images folder that decks can use |
| `analyze_outline` | Runs heuristic checks on an outline before rendering |
| `export_presentation` | Exports a previously generated deck |
| `generate_presentation` | Server-side LLM: raw text in, deck out. **Only registered when the server has an LLM configured.** |

Resources: `txt2pptx://schema/outline` (JSON schema), `txt2pptx://templates/{name}`, and
`txt2pptx://exports/{filename}` (the `.pptx` bytes). Prompt: `create_deck`.

**Claude Desktop / Claude Code (stdio).** Add to your MCP config (`claude_desktop_config.json`, or `.mcp.json` for Claude Code):

```json
{
  "mcpServers": {
    "txt2pptx": {
      "command": "uvx",
      "args": ["--from", "txt2pptx[mcp] @ git+https://github.com/blackbyte7/txt2pptx", "txt2pptx-mcp"]
    }
  }
}
```

From a local checkout, use `"command": "uv", "args": ["--directory", "/path/to/txt2pptx", "run", "txt2pptx-mcp"]`.
For Claude Code you can also run `claude mcp add txt2pptx -- uv --directory /path/to/txt2pptx run txt2pptx-mcp`.

Decks are written to `~/txt2pptx/exports` and pictures are read from `~/txt2pptx/images`, unless you set
`TXT2PPTX_HOME`, `TXT2PPTX_OUTPUT_DIR` or `TXT2PPTX_IMAGES_DIR`.

**Remote / shared (Streamable HTTP):**

```bash
txt2pptx-mcp --transport streamable-http --host 127.0.0.1 --port 8000   # endpoint: http://127.0.0.1:8000/mcp
```

DNS-rebinding protection is always on. To serve other machines, set a bearer token. The server **refuses to
start on a non-loopback address without one**:

```bash
export TXT2PPTX_MCP_AUTH_TOKEN=$(openssl rand -hex 32)
export TXT2PPTX_MCP_ALLOWED_HOSTS='["decks.example.com:*"]'
txt2pptx-mcp --transport streamable-http --host 0.0.0.0
```

Clients must send `Authorization: Bearer <token>`. In Claude Code, for example:
`claude mcp add --transport http txt2pptx https://decks.example.com/mcp --header "Authorization: Bearer <token>"`.
Terminate TLS in front of the server. If an authenticating reverse proxy already protects it, you can opt out
of the token with `TXT2PPTX_MCP_ALLOW_UNAUTHENTICATED=true`.

## Docker

```bash
docker build -t txt2pptx .
docker run --rm -p 127.0.0.1:7860:7860 --env-file .env -v txt2pptx-data:/data txt2pptx           # web UI
docker run --rm -p 127.0.0.1:8000:8000 -e TXT2PPTX_MCP_AUTH_TOKEN="$(openssl rand -hex 32)" \
    -v txt2pptx-data:/data txt2pptx mcp --transport streamable-http                              # MCP server
docker compose up ui        # or: docker compose up mcp (token in .env)
```

The image runs as a non-root user and includes LibreOffice and fonts for PDF/PNG export: metric-compatible
replacements for Calibri and Cambria, and Noto for most other scripts including Chinese, Japanese and Korean.
Generated files live in the `/data` volume, pictures belong in `/data/images`.

## Configuration

All settings are environment variables, optionally in a `.env` file. See [`.env.example`](.env.example) for
the full list. The most important ones:

| Variable | Default | Purpose |
|---|---|---|
| `OPENAI_API_KEY` / `ANTHROPIC_API_KEY` | – | LLM access (not needed for `build` or MCP `create_presentation`) |
| `OPENAI_MODEL` / `ANTHROPIC_MODEL` | `gpt-6.3-astra` / `claude-sonnet-5-6` | Model names |
| `OPENAI_BASE_URL` | – | OpenAI-compatible server, e.g. `http://localhost:11434/v1` for Ollama. Needs no key |
| `LLM_STRUCTURED_OUTPUT` | `json_schema` | `function_calling` for servers without JSON-schema output |
| `LLM_MAX_TOKENS` | `32000` | Output limit per request, including the model's thinking |
| `TXT2PPTX_HOME` | `.` (MCP: `~/txt2pptx`) | Base for relative paths (`exports/`, `images/`, `cache/`, `logs/`) |
| `TXT2PPTX_IMAGES_DIR` | `images` | Pictures that decks may use by file name |
| `TXT2PPTX_SERVER_NAME` | `127.0.0.1` | Web UI bind address. Set `TXT2PPTX_UI_AUTH=user:pass` when exposing it |
| `TXT2PPTX_EXPORT_RETENTION_HOURS` | `72` | Deletes old *generated* files automatically (`0` = keep forever) |
| `TXT2PPTX_MAX_CONCURRENT_JOBS` | `4` | Decks built or exported at the same time (web UI and MCP) |
| `TXT2PPTX_MCP_AUTH_TOKEN` | – | Bearer token for the MCP HTTP transport (required for non-loopback binds) |
| `TXT2PPTX_ENABLE_CODE_EXECUTION` | `false` | Experimental mode that executes LLM-written python-pptx code |
| `TXT2PPTX_DOCS_PATH` | `data/python-pptx-documentation.pdf` | Optional python-pptx docs for the experimental code mode (OpenAI only) |

## Outline format

The outline is plain JSON. Print its schema with `txt2pptx schema`. Complete examples are in
[`examples/bike-sharing.json`](examples/bike-sharing.json) and
[`examples/quarterly-review.json`](examples/quarterly-review.json).

```json
{
  "metadata": {"title": "Q1 Review"},
  "slides": [
    {"slide_type": "title", "title": "Q1 Review", "subtitle": "Sales & Operations"},
    {"title": "Revenue grew 18%", "content_elements": [
      {"element_type": "text", "bullet_points": ["EMEA led growth", "Churn down to 2.1%"]},
      {"element_type": "chart", "chart_type": "column", "categories": ["Jan", "Feb", "Mar"],
       "series": [{"name": "Revenue (k$)", "values": [120, 135, 142]}]}
    ], "speaker_notes": "Mention the EMEA campaign."},
    {"title": "The new team", "content_elements": [
      {"element_type": "image", "source": "team.jpg", "alt_text": "Five people in the Berlin office"}]},
    {"slide_type": "closing", "title": "Next steps", "content_elements": [
      {"element_type": "text", "bullet_points": ["Hire 2 AEs", "Launch partner program"]}]}
  ]
}
```

## Security and privacy

- The experimental **code-generation mode** runs LLM-written Python. It is **off by default**. When enabled,
  the code passes two independent layers:
  - a static allow-list of modules and of the names that may be used from them. Private attributes, module
    objects (which lead to others, like `typing.sys`), and everything that evaluates strings are rejected
  - an isolated interpreter (`python -I`) in an empty temp directory with no credentials, a timeout,
    POSIX resource limits, and a runtime guard ([PEP 578](https://peps.python.org/pep-0578/)). While it is active,
    nothing can be imported, compiled or evaluated, and processes, network, native code, and files outside
    the work directory are off limits. The first violation ends the process.

  Checks inside the same process make an escape hard, not impossible. Enable this mode only in a container that
  holds no secrets.
- The web UI binds to localhost by default. Before exposing it, set `TXT2PPTX_UI_AUTH`, because the UI can spend the
  server's API key. It only serves the files of the current request, never the output directory.
- The MCP HTTP transport needs `TXT2PPTX_MCP_AUTH_TOKEN` for any non-loopback bind. MCP clients can only read
  decks txt2pptx generated, and pictures from the images folder.
- Images are referenced by file name, never by path or URL. They are decoded and re-encoded before use, which
  rejects malformed files and removes metadata such as GPS positions.
- **What leaves your machine:** the document text goes to the LLM provider you selected and nowhere else. OpenAI
  requests are sent with `store: false`. The web UI loads nothing from third parties and sends no usage statistics.
- Export retention only deletes files txt2pptx generated (`<name>_<timestamp>_<id>.*`), so the output directory
  can safely be a folder that also holds your own files.
- Requests are bounded: at most 200 slides per outline, plus limits on bullets, table and chart sizes, and text length.
  Uploads are size-limited, `.docx`/`.pptx` zip bombs are rejected, PDFs are read up to 1,000 pages, and
  extraction stops at `TXT2PPTX_MAX_INPUT_CHARS`.
- CI runs `pip-audit` against the lockfile on every dependency change and weekly, and Dependabot keeps
  dependencies current.

## Development

```bash
uv sync --all-extras
uv run pytest -n auto --cov  # tests (no API keys or network needed)
uv run ruff check . && uv run ruff format --check . && uv run mypy
```

<details>
<summary><b>Project layout</b></summary>

```
src/txt2pptx/
  config.py          typed settings (pydantic-settings)
  schemas.py         PresentationOutline & friends (the contract with the renderer)
  draft.py           the smaller outline format requested from LLMs, and its conversion
  llm.py             chat models for each provider, readable provider errors
  chains.py          LLM calls with native structured output
  pptx_generator.py  deterministic outline -> .pptx renderer
  master.py          reads a company's PowerPoint master and finds its layouts
  master_generator.py  renders into such a master
  layout.py          text measurement, font fitting, table and grid layout
  theme.py           writes a template into the PowerPoint theme and layouts
  colors.py          contrast checks and derived chart colors
  images.py          safe access to pictures
  pipeline.py        PresentationService used by UI, CLI and MCP
  exporters.py       PDF / PNG / HTML export
  loaders.py         text extraction for input documents
  rag.py             optional retrieval over reference docs
  sandbox.py         validation + isolated execution for code mode
  templates.py       template loading/customization (+ builtin_templates/*.json)
  ui.py · cli.py · mcp_server.py
```

</details>

## License

[MIT](LICENSE)
