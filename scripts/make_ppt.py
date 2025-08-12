#!/usr/bin/env python3

import sys
import subprocess

try:
    from pptx import Presentation
    from pptx.util import Inches, Pt
except ImportError:  # Install dependency if missing
    subprocess.check_call([sys.executable, "-m", "pip", "install", "python-pptx"])
    from pptx import Presentation
    from pptx.util import Inches, Pt

from pptx.enum.text import PP_ALIGN


def add_bulleted_paragraphs(text_frame, bullet_points):
    if not bullet_points:
        return
    # Set first paragraph
    text_frame.clear()
    first_paragraph = text_frame.paragraphs[0]
    first_paragraph.text = bullet_points[0]
    first_paragraph.level = 0

    # Add remaining bullets
    for bullet_text in bullet_points[1:]:
        paragraph = text_frame.add_paragraph()
        paragraph.text = bullet_text
        paragraph.level = 0


def create_starter_presentation(output_path: str) -> None:
    presentation = Presentation()

    # Ensure 16:9
    presentation.slide_width = Inches(13.33)
    presentation.slide_height = Inches(7.5)

    # Title slide
    title_slide_layout = presentation.slide_layouts[0]
    title_slide = presentation.slides.add_slide(title_slide_layout)
    title_slide.shapes.title.text = "Your Presentation Title"
    subtitle_placeholder = title_slide.placeholders[1]
    subtitle_placeholder.text = "Subtitle or tagline"

    # Agenda slide
    title_and_content_layout = presentation.slide_layouts[1]
    agenda_slide = presentation.slides.add_slide(title_and_content_layout)
    agenda_slide.shapes.title.text = "Agenda"
    agenda_tf = agenda_slide.placeholders[1].text_frame
    add_bulleted_paragraphs(
        agenda_tf,
        [
            "Introduction",
            "Problem / Opportunity",
            "Approach / Solution",
            "Results / Next Steps",
            "Q&A",
        ],
    )

    # Introduction slide
    intro_slide = presentation.slides.add_slide(title_and_content_layout)
    intro_slide.shapes.title.text = "Introduction"
    intro_tf = intro_slide.placeholders[1].text_frame
    add_bulleted_paragraphs(
        intro_tf,
        [
            "Context and background",
            "Objective of this presentation",
            "Key stakeholders / audience",
        ],
    )

    # Problem / Opportunity slide
    problem_slide = presentation.slides.add_slide(title_and_content_layout)
    problem_slide.shapes.title.text = "Problem / Opportunity"
    problem_tf = problem_slide.placeholders[1].text_frame
    add_bulleted_paragraphs(
        problem_tf,
        [
            "Current state and pain points",
            "Impact on business/users",
            "What success looks like",
        ],
    )

    # Approach / Solution slide
    solution_slide = presentation.slides.add_slide(title_and_content_layout)
    solution_slide.shapes.title.text = "Approach / Solution"
    solution_tf = solution_slide.placeholders[1].text_frame
    add_bulleted_paragraphs(
        solution_tf,
        [
            "Strategy and methodology",
            "Key components / features",
            "Timeline and milestones",
        ],
    )

    # Results / Metrics slide
    results_slide = presentation.slides.add_slide(title_and_content_layout)
    results_slide.shapes.title.text = "Results / Metrics"
    results_tf = results_slide.placeholders[1].text_frame
    add_bulleted_paragraphs(
        results_tf,
        [
            "Outcome highlights",
            "Quantitative metrics",
            "Qualitative feedback",
        ],
    )

    # Next Steps slide
    next_steps_slide = presentation.slides.add_slide(title_and_content_layout)
    next_steps_slide.shapes.title.text = "Next Steps"
    next_tf = next_steps_slide.placeholders[1].text_frame
    add_bulleted_paragraphs(
        next_tf,
        [
            "Immediate actions",
            "Owners and deadlines",
            "Risks and mitigations",
        ],
    )

    # Q&A slide
    qa_slide = presentation.slides.add_slide(title_and_content_layout)
    qa_slide.shapes.title.text = "Q&A"
    qa_tf = qa_slide.placeholders[1].text_frame
    qa_tf.text = "Questions?"
    qa_tf.paragraphs[0].alignment = PP_ALIGN.LEFT

    presentation.save(output_path)


if __name__ == "__main__":
    output = "/workspace/presentation.pptx"
    create_starter_presentation(output)
    print(f"Created: {output}")