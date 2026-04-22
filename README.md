# PPT Gen

A Python tool that generates professional PowerPoint presentations from markdown files. Write (or let AI write) your content in markdown, pick a template, and get a polished `.pptx` — either through a **web UI** or the **command line**.

## Features

- **AI-Powered Drafting** — describe a topic and an LLM writes the slide markdown for you
- **Markdown → PPTX** — automatic layout detection (title, agenda, section, content, closing)
- **Corporate Templates** — drop any `.pptx` in `templates/` and the tool reads its layouts, footers, colors and fonts
- **Inline Formatting** — `**bold**` text and nested bullet points carry over to slides
- **Built-in Themes** — modern, tech, nature, elegant, vibrant, corporate, creative, dark
- **Two interfaces** — Streamlit web UI *or* CLI, your choice

---

## Installation

```bash
git clone <repo-url>
cd ppt-gen
python -m venv .venv && source .venv/bin/activate
pip install -r requirements.txt
```

Place your corporate `.pptx` template in `templates/`, or generate the built-in ones:

```bash
python app/main.py template --all
```

### Environment variables

Create a `.env` file with your LLM settings:

```
LLM_BASE_URL=""
LLM_MODEL=""
LLM_API_KEY=none
```

Both the web UI and the CLI read from this file automatically.

---

## Usage

### Option A — Web UI (recommended)

The Streamlit interface walks you through two steps visually: draft the markdown with AI, review/edit it, then generate the PPTX and download it.

**Run with Docker (one command):**

```bash
docker compose up --build
```

**Or run locally:**

```bash
streamlit run app/app.py
```

Then open [http://localhost:8501](http://localhost:8501).

From the sidebar you can choose the template and adjust LLM settings. The workflow is:

1. **Step 1** — Enter a topic, number of slides, language and speaker → click *Generate Markdown* → the AI draft appears in an editable text box.
2. **Step 2** — Click *Generate PPTX* → download the presentation.

> Templates are mounted as a Docker volume (`templates/`), so you can add or swap `.pptx` files without rebuilding the image.

---

### Option B — Command Line

#### Draft markdown with AI

```bash
python app/main.py draft --topic "AI in Healthcare" \
  -o input-md/ai_health.md \
  --speaker "Claudia Garmendia" \
  --slides 8
```

#### Convert markdown to PPTX

```bash
python app/main.py generate -i input-md -o output-ppt \
  --template templates/hpe_template_2026.pptx
```

You can skip the draft step and write the markdown yourself — just follow the format described below.

#### CLI options

**`draft`** — generate markdown with AI

| Option | Description |
|--------|-------------|
| `--topic` | Presentation topic or detailed prompt *(required)* |
| `-o, --output` | Output `.md` path (default: `input-md/draft.md`) |
| `--speaker` | Speaker name for title / closing slides |
| `--slides` | Approximate number of content slides (default: 7) |
| `--language` | Presentation language (auto-detected if omitted) |
| `--base-url` | LLM API base URL (or `LLM_BASE_URL` env) |
| `--model` | Model name (or `LLM_MODEL` env) |
| `--api-key` | API key (or `LLM_API_KEY` env) |

**`generate`** — convert markdown to PPTX

| Option | Description |
|--------|-------------|
| `-i, --input` | Input directory with `.md` files *(required)* |
| `-o, --output` | Output directory for `.pptx` files *(required)* |
| `-t, --template` | Template path (default: `templates/modern_template.pptx`) |
| `-m, --mode` | `simple` or `detailed` (default: simple) |
| `-c, --clean` | Remove existing PPTX files in output dir first |

**`template`** — generate built-in themes

```bash
python app/main.py template --all                 # all themes
python app/main.py template --theme dark -o templates/dark.pptx
```

**`check`** — verify environment and dependencies

```bash
python app/main.py check
```


## Project Structure

```
ppt-agents/
├── src/
│   ├── __init__.py               # Module exports
│   ├── llm_md_generator.py       # AI-powered markdown generation
│   ├── ppt_generator.py          # Core PPT generation
│   ├── ppt_template_generator.py # Built-in template creation
│   ├── ppt_template_reader.py    # Template reading
│   ├── layout_analyzer.py        # Content layout analysis
│   ├── md_reader.py              # Markdown file parsing
│   └── ppt_gen.py                # Detailed PPT generator
├── templates/                    # PowerPoint templates (.pptx)
├── input-md/                     # Input markdown files
├── output-ppt/                   # Generated presentations
├── app/
│   ├── app.py                    # Streamlit web UI
│   └── main.py                   # Unified CLI entry point
├── Dockerfile                    # Container image
├── docker-compose.yml            # One-command deploy
├── .env                          # LLM settings (not committed)
├── requirements.txt              # Python dependencies
├── LICENSE                       # MIT License
└── README.md                     # This file
```

## Markdown Format

The tool supports standard markdown with the following features:

### Headings
- `#` - Main title (creates title slide)
- `##` - Section headers (creates section slides)
- `###` - Subsection headers

### Content Elements
- Bullet lists (`-` or `*`)
- Numbered lists (`1.`, `2.`, etc.)
- Tables (pipe-delimited format)
- Code blocks (fenced with triple backticks)
- Links and references

### Slide Separation
Use `---` on its own line to separate slides.

### Example Markdown

```markdown
# Presentation Title
- **Subtitle**: Brief description
- **Speaker**: Your Name
- **Date**: April 2026

---

## Agenda
1. Introduction
2. Key Topics
3. Conclusion

---

## Introduction
- First point
- Second point
- **Important**: This text will be bold in the slide
  - Sub-bullet point

---

## Key Applications
- **Feature A**: Description of feature A
- **Feature B**: Description of feature B
- **Feature C**: Description of feature C

---

## Conclusion
- Summary point 1
- Summary point 2
- Next steps

---

# Thank you
- **Subtitle**: Your Name
```

## References

- [ppt-agents](https://github.com/chenxingqiang/ppt-agents) — original project this tool is based on

## Contributors

- Claudia Garmendia - [github](https://github.com/claudia-garmendia-hpeprod)

