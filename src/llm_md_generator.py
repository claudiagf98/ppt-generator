"""
LLM-based Markdown generator for PPT slides.

Generates presentation markdown from a topic/prompt using an OpenAI-compatible LLM endpoint.
"""

import os
import json
import logging
from typing import Optional

logger = logging.getLogger(__name__)

SYSTEM_PROMPT = """You are a presentation content writer. Given a topic and optional details, generate a markdown file for a PowerPoint presentation.

Follow this EXACT format — each slide is separated by `---`:

```
# Presentation Title
- **Subtitle**: Brief description
- **Speaker**: Speaker Name
- **Date**: Date

---

## Agenda
1. First topic
2. Second topic
3. Third topic

---

## First Topic Title
- Key point 1
- Key point 2
- Key point 3
  - Sub-point if needed

---

## Second Topic Title
- Key point 1
- Key point 2
- Key point 3

---

## Conclusion
- Summary point 1
- Summary point 2
- Next steps

---

# Thank you
- **Subtitle**: Speaker Name
```

Rules:
- Use `#` for the title slide and closing slide only
- Use `##` for all other slides
- Use `- ` bullet points for content
- Use `  - ` (2 spaces) for sub-bullets
- Separate slides with `---` on its own line
- Keep 3-5 bullet points per slide for readability
- Always include: title slide, agenda, content slides, conclusion, thank you slide
- Write in the same language as the user's prompt
- Do NOT include any explanation outside the markdown — output ONLY the markdown content
"""


def generate_md_from_llm(
    topic: str,
    output_path: str,
    base_url: str = None,
    api_key: str = None,
    model: str = None,
    num_slides: int = 7,
    language: str = None,
    speaker: str = None,
) -> str:
    """
    Generate a presentation markdown file using an LLM.

    Args:
        topic: The presentation topic or detailed prompt
        output_path: Where to save the generated .md file
        base_url: OpenAI-compatible API base URL
        api_key: API key (use "none" for endpoints without auth)
        model: Model name
        num_slides: Approximate number of slides to generate
        language: Language for the presentation (auto-detected from topic if not set)
        speaker: Speaker name for the title/closing slides

    Returns:
        Path to the generated markdown file
    """
    try:
        from openai import OpenAI
    except ImportError:
        raise ImportError("openai package required. Install with: pip install openai")

    base_url = base_url or os.environ.get("LLM_BASE_URL", "http://10.10.78.12:8080/v1")
    api_key = api_key or os.environ.get("LLM_API_KEY", "none")
    model = model or os.environ.get("LLM_MODEL", "Qwen/Qwen3-VL-30B-A3B-Instruct-FP8")

    client = OpenAI(base_url=base_url, api_key=api_key)

    user_prompt = f"Create a presentation about: {topic}\n"
    user_prompt += f"Target approximately {num_slides} content slides (plus title, agenda, conclusion, thank you).\n"
    if speaker:
        user_prompt += f"Speaker: {speaker}\n"
    if language:
        user_prompt += f"Write the presentation in {language}.\n"

    logger.info(f"Generating markdown via LLM ({model})...")
    logger.info(f"Topic: {topic}")

    response = client.chat.completions.create(
        model=model,
        messages=[
            {"role": "system", "content": SYSTEM_PROMPT},
            {"role": "user", "content": user_prompt},
        ],
        temperature=0.7,
        max_tokens=4096,
    )

    content = response.choices[0].message.content.strip()

    # Strip markdown code fences if present
    if content.startswith("```"):
        lines = content.split("\n")
        if lines[0].startswith("```"):
            lines = lines[1:]
        if lines and lines[-1].strip() == "```":
            lines = lines[:-1]
        content = "\n".join(lines)

    os.makedirs(os.path.dirname(output_path) or ".", exist_ok=True)
    with open(output_path, "w", encoding="utf-8") as f:
        f.write(content)

    slide_count = content.count("\n---\n") + 1
    logger.info(f"Generated {slide_count} slides -> {output_path}")
    return output_path
