"""
Calls the Anthropic API to generate slide content JSON for a given topic.
Validates consecutive-archetype constraint; re-prompts to fix if violated.
"""

import json
import os
import re
import anthropic

MODEL = "claude-sonnet-4-6"
MAX_RETRIES = 3

SYSTEM_PROMPT = """You are a professional presentation strategist and data storyteller.
Your job is to produce the JSON content for a PowerPoint presentation.

OUTPUT RULES — CRITICAL:
1. Output ONLY valid JSON. No markdown code fences, no prose, no explanation.
2. The JSON must conform exactly to the schema provided by the user.
3. Slide 1 archetype must be "A" (cover). Last slide archetype must be "K" (closing).
4. NO two consecutive slides may share the same archetype letter.
5. Use archetypes B through J creatively and varied throughout middle slides.
6. Every slide must have a compelling, content-rich title (≤ 60 chars).
7. Populate only the fields relevant to each archetype; omit or null the rest.

ARCHETYPE REFERENCE:
A=Cover, B=Bold-stat, C=Three-column, D=Chart, E=Timeline,
F=Quote, G=Comparison, H=Process, I=Data-mosaic, J=Callout, K=Closing
"""

JSON_SCHEMA = """{
  "topic": "<string>",
  "palette": "<ocean|earth|forest|sunset|midnight|savanna>",
  "slides": [
    {
      "index": 1,
      "archetype": "A",
      "title": "<string ≤ 60 chars>",
      "subtitle": "<string ≤ 120 chars | null>",
      "body": "<string ≤ 300 chars | null>",
      "bullets": ["<string ≤ 80 chars>"],
      "stat": {"value": "<string>", "label": "<string ≤ 60 chars>"},
      "quote": {"text": "<string ≤ 200 chars>", "attribution": "<string ≤ 80 chars>"},
      "chart": {"type": "<bar|pie|line>", "title": "<string>", "labels": ["<string>"], "values": [0.0]},
      "columns": [{"heading": "<string ≤ 40 chars>", "body": "<string ≤ 120 chars>"}],
      "timeline": [{"label": "<string ≤ 30 chars>", "description": "<string ≤ 80 chars>"}],
      "steps": [{"label": "<string ≤ 30 chars>", "description": "<string ≤ 80 chars>"}],
      "kpis": [{"value": "<string>", "label": "<string ≤ 40 chars>"}],
      "left": {"heading": "<string ≤ 40 chars>", "bullets": ["<string ≤ 80 chars>"]},
      "right": {"heading": "<string ≤ 40 chars>", "bullets": ["<string ≤ 80 chars>"]},
      "cta": "<string ≤ 120 chars | null>",
      "speaker_notes": "<string | null>"
    }
  ]
}"""


def _build_user_prompt(topic: str, slide_count: int, palette_hint: str | None) -> str:
    palette_instruction = (
        f'Use palette "{palette_hint}".' if palette_hint
        else "Auto-select the most appropriate palette for the topic."
    )
    return (
        f"Create a {slide_count}-slide presentation on the topic:\n\n"
        f'"{topic}"\n\n'
        f"{palette_instruction}\n\n"
        "JSON schema to follow exactly:\n"
        f"{JSON_SCHEMA}\n\n"
        "Rules:\n"
        "• slide[0].archetype = 'A' (cover)\n"
        f"• slide[{slide_count - 1}].archetype = 'K' (closing)\n"
        "• No two consecutive slides share the same archetype letter.\n"
        "• For archetype B: include stat.value and stat.label.\n"
        "• For archetype C: include exactly 3 columns.\n"
        "• For archetype D: include chart with labels and values.\n"
        "• For archetype E: include 3-5 timeline steps.\n"
        "• For archetype F: include quote.text and quote.attribution.\n"
        "• For archetype G: include left and right objects each with heading and bullets.\n"
        "• For archetype H: include 3-5 steps.\n"
        "• For archetype I: include 2-3 kpis.\n"
        "• For archetype K: include cta.\n"
        "Output raw JSON only."
    )


def _fix_prompt(topic: str, slide_count: int, palette_hint: str | None,
                prev_archetypes: list[str], violations: list[tuple[int, str, str]]) -> str:
    viol_text = "\n".join(
        f"  Slides {a+1} and {a+2} both use archetype '{lt}'"
        for a, lt, _ in violations
    )
    return (
        _build_user_prompt(topic, slide_count, palette_hint) + "\n\n"
        "⚠️ YOUR PREVIOUS RESPONSE HAD CONSECUTIVE ARCHETYPE VIOLATIONS:\n"
        f"{viol_text}\n\n"
        f"Your previous archetype sequence was: {prev_archetypes}\n"
        "Fix ALL violations. No two consecutive slides may share the same archetype."
    )


def _extract_json(text: str) -> str:
    """Strip markdown fences if the model wrapped its output."""
    text = text.strip()
    # Remove ```json ... ``` or ``` ... ``` wrappers
    fence = re.match(r"^```(?:json)?\s*([\s\S]+?)\s*```$", text)
    if fence:
        return fence.group(1)
    # Find first { to last }
    start = text.find("{")
    end = text.rfind("}")
    if start != -1 and end != -1:
        return text[start : end + 1]
    return text


def _validate(data: dict) -> list[tuple[int, str, str]]:
    """Return list of (index, archetype_a, archetype_b) for consecutive violations."""
    slides = data.get("slides", [])
    violations = []
    for i in range(len(slides) - 1):
        a = slides[i].get("archetype", "")
        b = slides[i + 1].get("archetype", "")
        if a and b and a.upper() == b.upper():
            violations.append((i, a.upper(), b.upper()))
    return violations


def generate_content(topic: str, slide_count: int = 10,
                     palette_hint: str | None = None) -> dict:
    """Call the API and return validated JSON dict."""
    api_key = os.environ.get("ANTHROPIC_API_KEY", "")
    client = anthropic.Anthropic(api_key=api_key)

    user_prompt = _build_user_prompt(topic, slide_count, palette_hint)
    messages = [{"role": "user", "content": user_prompt}]

    for attempt in range(MAX_RETRIES):
        response = client.messages.create(
            model=MODEL,
            max_tokens=8192,
            system=SYSTEM_PROMPT,
            messages=messages,
        )
        raw = response.content[0].text
        json_str = _extract_json(raw)

        try:
            data = json.loads(json_str)
        except json.JSONDecodeError as e:
            if attempt == MAX_RETRIES - 1:
                raise ValueError(f"Model returned invalid JSON after {MAX_RETRIES} attempts: {e}")
            # Ask model to fix its JSON
            messages = [
                {"role": "user", "content": user_prompt},
                {"role": "assistant", "content": raw},
                {"role": "user", "content": f"Your JSON was invalid: {e}. Output only valid JSON."},
            ]
            continue

        violations = _validate(data)
        if not violations:
            return data

        if attempt < MAX_RETRIES - 1:
            prev_archetypes = [s.get("archetype", "?") for s in data.get("slides", [])]
            fix = _fix_prompt(topic, slide_count, palette_hint, prev_archetypes, violations)
            messages = [
                {"role": "user", "content": user_prompt},
                {"role": "assistant", "content": raw},
                {"role": "user", "content": fix},
            ]
        else:
            # Best-effort: auto-fix by swapping archetypes
            slides = data["slides"]
            available = list("BCDEFGHIJ")
            used_set = set(s.get("archetype", "") for s in slides)
            for i in range(len(slides) - 1):
                if slides[i].get("archetype", "") == slides[i + 1].get("archetype", ""):
                    for alt in available:
                        if alt != slides[i].get("archetype", "") and (
                            i + 2 >= len(slides) or alt != slides[i + 2].get("archetype", "")
                        ):
                            slides[i + 1]["archetype"] = alt
                            break
            return data

    return data
