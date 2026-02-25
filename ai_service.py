import os
import json
import re
from groq import Groq
from dotenv import load_dotenv

load_dotenv()

client = Groq(api_key=os.getenv("GROQ_API_KEY"))

# ── Prompt Templates ──

ACADEMIC_PROMPT = """You are a professional academic presentation designer creating engineering-grade seminar decks.

Create a FULLY PROFESSIONAL academic seminar presentation with 10-12 slides.

Topic: {topic}

Professional Design Rules:
- Academic engineering tone with deep, informative content
- Each bullet point must be a COMPLETE sentence or phrase with real information (not vague)
- Include actual facts, statistics, examples, year references, researcher names where relevant
- Maximum 6 bullet points per slide, each with 15-30 words of real substance
- Use short powerful titles (3-6 words)
- Maintain logical storytelling flow: Intro → Concepts → Deep Dive → Applications → Conclusion

Return ONLY valid JSON with NO explanation text.

JSON FORMAT:
{{
  "title": "Presentation Title",
  "slides": [
    {{
      "layout": "layout_type",
      "title": "Slide Title",
      "left_content": ["bullet1", "bullet2"],
      "right_content": ["bullet1", "bullet2"],
      "main_content": ["bullet1", "bullet2"],
      "flow_steps": ["Step 1 label", "Step 2 label", "Step 3 label"],
      "notes": "Speaker notes"
    }}
  ]
}}

Allowed layout types: title_slide, title_content, two_column, section_header, comparison, flowchart, diagram_focus, summary

Layout rules:
- title_slide: main_content[0] = subtitle, main_content[1] = description (2-3 sentences)
- title_content: title + main_content bullets (5-6 detailed items)
- two_column: left_content + right_content (first item in each is the column header, followed by 4-5 items)
- section_header: transition slide with title + main_content[0] as subtitle
- comparison: left_content vs right_content for comparing two things (first item = label/header)
- flowchart: title + flow_steps array with 4-6 process steps (generates a visual flow diagram)
- diagram_focus: title + main_content describing components/architecture (5-6 items with detailed descriptions)
- summary: key takeaways in main_content (4-6 substantial items)

IMPORTANT: You MUST include at least 1 flowchart slide and at least 1 comparison slide. Use a good mix of all layouts.
Start with title_slide, end with summary. Include at least 1 section_header for transitions.

Make every bullet INFORMATION-RICH with specific details — NOT vague filler text.
Return ONLY JSON."""

PROMPT_TO_PPT = """You are an expert presentation designer. Convert the following prompt into a professional, information-rich presentation with 10-12 slides.

User Prompt: {topic}

Return ONLY valid JSON.

JSON FORMAT:
{{
  "title": "Presentation Title",
  "slides": [
    {{
      "layout": "layout_type",
      "title": "Slide Title",
      "left_content": [],
      "right_content": [],
      "main_content": [],
      "flow_steps": [],
      "notes": ""
    }}
  ]
}}

Allowed layouts: title_slide, title_content, two_column, section_header, comparison, flowchart, diagram_focus, summary

Rules:
- Each bullet must be 15-30 words of real, specific information
- Include facts, examples, statistics where possible
- Maximum 6 bullets per slide
- flow_steps: array of 4-6 step labels for flowchart slides
- Include at least 1 flowchart slide and 1 comparison slide
- Use varied layouts for visual interest
- Start with title_slide, end with summary
Return ONLY JSON."""

QUICK_PROMPT = """Create a concise but information-rich 6-8 slide overview presentation.

Topic: {topic}

Return ONLY valid JSON.

JSON FORMAT:
{{
  "title": "Presentation Title",
  "slides": [
    {{
      "layout": "layout_type",
      "title": "Slide Title",
      "left_content": [],
      "right_content": [],
      "main_content": [],
      "flow_steps": [],
      "notes": ""
    }}
  ]
}}

Allowed layouts: title_slide, title_content, two_column, comparison, flowchart, summary
Include 1 flowchart slide. Each bullet should be 15-25 words with real substance. Max 5 bullets per slide.
Return ONLY JSON."""

CREATIVE_PROMPT = """You are a creative presentation designer known for bold, storytelling-driven decks with rich content.

Create a visually striking and content-rich presentation with 10-12 slides.

Topic: {topic}

Return ONLY valid JSON.

JSON FORMAT:
{{
  "title": "Presentation Title",
  "slides": [
    {{
      "layout": "layout_type",
      "title": "Slide Title",
      "left_content": [],
      "right_content": [],
      "main_content": [],
      "flow_steps": [],
      "notes": ""
    }}
  ]
}}

Allowed layouts: title_slide, title_content, two_column, section_header, comparison, flowchart, diagram_focus, summary
Use dramatic titles. Each bullet: 15-30 words of compelling, specific content. Include facts and examples.
Include at least 1 flowchart and 1 comparison slide. Make it engaging and story-driven.
Return ONLY JSON."""


PROMPTS = {
    "academic": ACADEMIC_PROMPT,
    "prompt-to-ppt": PROMPT_TO_PPT,
    "quick": QUICK_PROMPT,
    "creative": CREATIVE_PROMPT,
}


def generate_slides(topic: str, mode: str = "academic") -> dict:
    """Call Groq AI to generate slide JSON for the given topic and mode."""
    template = PROMPTS.get(mode, ACADEMIC_PROMPT)
    prompt = template.format(topic=topic)

    chat_completion = client.chat.completions.create(
        messages=[
            {
                "role": "system",
                "content": "You are a professional presentation JSON generator. Return ONLY valid JSON, nothing else. No markdown fences, no explanation. Generate rich, detailed, information-dense content for every slide."
            },
            {"role": "user", "content": prompt}
        ],
        model="llama-3.3-70b-versatile",
        temperature=0.7,
        max_tokens=6000,
        response_format={"type": "json_object"},
    )

    raw = chat_completion.choices[0].message.content.strip()

    # Clean up potential markdown fences
    raw = re.sub(r'^```(?:json)?\s*', '', raw)
    raw = re.sub(r'\s*```$', '', raw)

    data = json.loads(raw)

    # Validate and normalize
    if "slides" not in data:
        raise ValueError("AI response missing 'slides' key")

    for slide in data["slides"]:
        slide.setdefault("layout", "title_content")
        slide.setdefault("title", "")
        slide.setdefault("left_content", [])
        slide.setdefault("right_content", [])
        slide.setdefault("main_content", [])
        slide.setdefault("flow_steps", [])
        slide.setdefault("notes", "")

    return data
