import json
import re
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor


INPUT_FILE = "course.json"
OUTPUT_FILE = "course_slides.pptx"

GENERATE_NOTES = False
SLIDE_MODE = "concise" if GENERATE_NOTES else "detailed"


TEMPLATES = {
    "Beginner": {
        "bg": (245, 250, 255),
        "title": (20, 80, 160),
        "text": (45, 45, 45),
        "accent": (0, 150, 220),
        "font_size": 24,
        "max_words": 55,
        "max_bullets": 4
    },
    "Intermediate": {
        "bg": (248, 248, 248),
        "title": (35, 65, 120),
        "text": (45, 45, 45),
        "accent": (80, 120, 200),
        "font_size": 21,
        "max_words": 65,
        "max_bullets": 5
    },
    "Advanced": {
        "bg": (28, 32, 40),
        "title": (230, 235, 245),
        "text": (220, 220, 220),
        "accent": (90, 180, 255),
        "font_size": 18,
        "max_words": 75,
        "max_bullets": 6
    }
}


def get_template(audience):
    return TEMPLATES.get(audience, TEMPLATES["Beginner"])


def clean_text(text):
    return re.sub(r"\s+", " ", str(text)).strip()


def split_sentences(text):
    return re.split(r"(?<=[.!?])\s+", clean_text(text))


def set_slide_background(slide, template):
    bg = slide.background.fill
    bg.solid()
    bg.fore_color.rgb = RGBColor(*template["bg"])


def apply_title_style(shape, template):
    p = shape.text_frame.paragraphs[0]
    p.font.size = Pt(34)
    p.font.bold = True
    p.font.color.rgb = RGBColor(*template["title"])


def add_footer(slide, text, template):
    box = slide.shapes.add_textbox(
        Inches(0.5), Inches(7.05), Inches(12.3), Inches(0.3)
    )
    tf = box.text_frame
    tf.text = clean_text(text)
    tf.paragraphs[0].font.size = Pt(10)
    tf.paragraphs[0].font.color.rgb = RGBColor(*template["accent"])


def content_to_chunks(content, template, mode):
    sentences = split_sentences(content)

    if mode == "concise":
        return [sentences[:template["max_bullets"]]]

    chunks = []
    current = []

    for sentence in sentences:
        if not sentence:
            continue

        word_count = len(" ".join(current + [sentence]).split())

        if word_count <= template["max_words"]:
            current.append(sentence)
        else:
            if current:
                chunks.append(current)
            current = [sentence]

    if current:
        chunks.append(current)

    return chunks


def add_title_slide(prs, course, template):
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    set_slide_background(slide, template)

    slide.shapes.title.text = course.get("course_name", "Course")
    apply_title_style(slide.shapes.title, template)

    subtitle = slide.placeholders[1]
    subtitle.text = (
        f"Audience: {course.get('audience', 'Beginner')}\n"
        f"Duration: {course.get('duration_weeks', '')} week(s)"
    )

    for p in subtitle.text_frame.paragraphs:
        p.font.size = Pt(22)
        p.font.color.rgb = RGBColor(*template["text"])


def add_bullet_slide(prs, title, bullets, footer_text, template):
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    set_slide_background(slide, template)

    slide.shapes.title.text = clean_text(title)
    apply_title_style(slide.shapes.title, template)

    body = slide.placeholders[1]
    body.text = ""

    for bullet in bullets:
        if not clean_text(bullet):
            continue

        p = body.text_frame.add_paragraph()
        p.text = clean_text(bullet)
        p.level = 0
        p.font.size = Pt(template["font_size"])
        p.font.color.rgb = RGBColor(*template["text"])

    add_footer(slide, footer_text, template)


def add_module_intro_slide(prs, module, template):
    bullets = [
        f"Lesson: {module.get('lesson_title', '')}",
        f"Estimated Duration: {module.get('estimated_duration_minutes', '')} minutes"
    ]

    topics = module.get("topics_covered", [])
    if topics:
        bullets.append("Topics: " + ", ".join(topics[:3]))

    add_bullet_slide(
        prs,
        f"Module {module.get('module_number')}: {module.get('module_title')}",
        bullets,
        "Module Overview",
        template
    )


def add_summary_slide(prs, module, template):
    summary = module.get("summary", "")

    if not summary:
        return

    chunks = content_to_chunks(summary, template, "concise")

    add_bullet_slide(
        prs,
        "Lesson Summary",
        chunks[0],
        module.get("lesson_title", ""),
        template
    )


def add_practice_slide(prs, module, template):
    tasks = module.get("practice_tasks", [])

    if not tasks:
        return

    add_bullet_slide(
        prs,
        "Practice Tasks",
        tasks[:5],
        module.get("lesson_title", ""),
        template
    )


def generate_slides():
    with open(INPUT_FILE, "r", encoding="utf-8") as file:
        course = json.load(file)

    audience = course.get("audience", "Beginner")
    template = get_template(audience)

    prs = Presentation()
    prs.slide_width = Inches(13.33)
    prs.slide_height = Inches(7.5)

    add_title_slide(prs, course, template)

    for module in course.get("modules", []):
        add_module_intro_slide(prs, module, template)

        for section in module.get("lesson_sections", []):
            section_title = section.get("section_title", "Section")
            section_content = section.get("content", "")

            chunks = content_to_chunks(section_content, template, SLIDE_MODE)

            for index, chunk in enumerate(chunks, start=1):
                title = section_title

                if len(chunks) > 1:
                    title = f"{section_title} ({index}/{len(chunks)})"

                add_bullet_slide(
                    prs,
                    title,
                    chunk,
                    module.get("lesson_title", ""),
                    template
                )

        add_summary_slide(prs, module, template)
        add_practice_slide(prs, module, template)

    prs.save(OUTPUT_FILE)
    print(f"Slides generated successfully: {OUTPUT_FILE}")


if __name__ == "__main__":
    generate_slides()