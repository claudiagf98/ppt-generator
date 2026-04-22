# PPT Gen

A Python-based tool for automatically generating PowerPoint presentations from markdown files. This tool uses intelligent layout analysis to format and structure content, making it easy to create professional presentations from markdown documentation.

## Features

- **AI-Powered Markdown Generation**: Generate presentation content from a topic using an LLM (OpenAI-compatible endpoint)
- **Markdown to PowerPoint Conversion**: Convert markdown files to professional PPT presentations
- **Custom Template Support**: Use your own corporate templates (e.g. HPE) — the tool reads layouts, footers, and theme colors automatically
- **Automatic Content Layout**: Smart slide type detection (title, agenda, section, content, closing)
- **Inline Bold Formatting**: Supports `**bold**` text within bullet points
- **Multiple Built-in Themes**: modern, tech, nature, elegant, vibrant, corporate, creative, dark
- **Batch Processing**: Process multiple markdown files at once
- **Unified CLI**: Single command-line interface for all operations

## Installation

1. Clone the repository:

```bash
git clone 
cd ppt-gen
```

2. Create a virtual environment (recommended):

```bash
python -m venv .venv
source .venv/bin/activate  # On Windows: .venv\Scripts\activate
```

3. Install dependencies:

```bash
pip install -r requirements.txt
```

4. Generate default template:

```bash
python main.py template
```

## Quick Start

### Web UI (recommended)

The easiest way to use PPT Gen is the Streamlit web interface, which guides you through both steps — AI markdown drafting and PPTX generation — without touching the command line.

**With Docker Compose:**

```bash
docker compose up --build
```

Open [http://localhost:8501](http://localhost:8501) in your browser.

> The `.env` file is loaded automatically for LLM settings. Templates are mounted from `templates/`, so you can add or swap `.pptx` files without rebuilding the image.

**Without Docker:**

```bash
streamlit run app.py
```

### Check Environment

```bash
python main.py check
```

### Generate Built-in Templates

```bash
# Generate all theme templates
python main.py template --all

# Generate a specific theme
python main.py template --theme dark --output templates/dark_template.pptx
```

### Use a Custom Corporate Template

Place your `.pptx` template in `templates/` and pass it with `--template`:

```bash
python main.py generate -i input-md -o output-ppt --template templates/my_company_template.pptx
```

The tool will automatically detect layouts (Cover, Agenda, Divider, Title and Content, Thank You) and extract theme colors and fonts.

### Two-Step Workflow: AI Draft → PPT

**Step 1 — Generate markdown with AI:**

```bash
python main.py draft --topic "AI in Healthcare" -o input-md/ai_health.md --speaker "Claudia Garmendia" --slides 8
```

**Step 2 — Convert to PPT with your template:**

```bash
python main.py generate -i input-md -o output-ppt --template templates/hpe_template_2026.pptx
```

That's it! You can also skip Step 1 and write the markdown manually.

## CLI Reference

### `draft` — Generate Markdown with AI

| Option | Description |
|--------|-------------|
| `--topic` | Presentation topic or detailed prompt (required) |
| `-o, --output` | Output markdown file path (default: `input-md/draft.md`) |
| `--speaker` | Speaker name for title/closing slides |
| `--slides` | Approximate number of content slides (default: 7) |
| `--language` | Presentation language (auto-detected if not set) |
| `--base-url` | LLM API base URL (or set `LLM_BASE_URL` env var) |
| `--model` | LLM model name (or set `LLM_MODEL` env var) |
| `--api-key` | API key (or set `LLM_API_KEY` env var) |

### `generate` — Convert Markdown to PPT

| Option | Description |
|--------|-------------|
| `-i, --input` | Input directory with markdown files (required) |
| `-o, --output` | Output directory for PPT files (required) |
| `-t, --template` | Template path (default: `templates/modern_template.pptx`) |
| `-m, --mode` | Generation mode: `simple` or `detailed` (default: simple) |
| `-c, --clean` | Clean existing PPT files first |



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
├── app.py                        # Streamlit web UI
├── main.py                       # Unified CLI entry point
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

## Contributors

- Claudia Garmendia - [github](https://github.com/claudia-garmendia-hpeprod)

