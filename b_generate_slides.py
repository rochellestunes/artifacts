import json
import re
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor

INPUT_FILE = "course.json"
OUTPUT_FILE = "compressed_course_slides.pptx"

TEMPLATES = {
    "Beginner": {
        "bg": (245, 250, 255),
        "title": (20, 80, 160),
        "text": (45, 45, 45),
        "accent": (0, 150, 220),
        "font_size": 20,
        "max_bullets": 4,
        "max_words_per_bullet": 24
    },
    "Intermediate": {
        "bg": (248, 248, 248),
        "title": (35, 65, 120),
        "text": (45, 45, 45),
        "accent": (80, 120, 200),
        "font_size": 19,
        "max_bullets": 5,
        "max_words_per_bullet": 24
    },
    "Advanced": {
        "bg": (28, 32, 40),
        "title": (230, 235, 245),
        "text": (220, 220, 220),
        "accent": (90, 180, 255),
        "font_size": 17,
        "max_bullets": 6,
        "max_words_per_bullet": 26
    }
}


def clean_text(text):
    return re.sub(r"\s+", " ", str(text)).strip()


def split_sentences(text):
    return [s.strip() for s in re.split(r"(?<=[.!?])\s+", clean_text(text)) if s.strip()]


def trim_words(text, max_words):
    words = clean_text(text).split()
    if len(words) <= max_words:
        return clean_text(text)

    # Do not add "..."
    return " ".join(words[:max_words])


def get_template(audience):
    return TEMPLATES.get(audience, TEMPLATES["Beginner"])


def compress_content_to_bullets(content, template):
    sentences = split_sentences(content)
    bullets = []

    for sentence in sentences:
        if len(bullets) >= template["max_bullets"]:
            break

        sentence = clean_text(sentence)

        if len(sentence.split()) < 5:
            continue

        # Keep complete sentence if possible
        if len(sentence.split()) <= template["max_words_per_bullet"]:
            bullets.append(sentence)
        else:
            # Convert long sentence into shorter complete-looking point
            short_point = trim_words(sentence, template["max_words_per_bullet"])
            bullets.append(short_point)

    return bullets if bullets else ["Key concept overview"]


def set_background(slide, template):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(*template["bg"])


def style_title(shape, template):
    p = shape.text_frame.paragraphs[0]
    p.font.size = Pt(32)
    p.font.bold = True
    p.font.color.rgb = RGBColor(*template["title"])


def add_footer(slide, text, template):
    box = slide.shapes.add_textbox(Inches(0.5), Inches(7.05), Inches(12.2), Inches(0.3))
    tf = box.text_frame
    tf.text = clean_text(text)
    tf.paragraphs[0].font.size = Pt(10)
    tf.paragraphs[0].font.color.rgb = RGBColor(*template["accent"])


def add_title_slide(prs, course, template):
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    set_background(slide, template)

    slide.shapes.title.text = course.get("course_name", "Course")
    style_title(slide.shapes.title, template)

    subtitle = slide.placeholders[1]
    subtitle.text = (
        f"Level: {course.get('audience', 'Beginner')}\n"
        f"Duration: {course.get('duration_weeks', '')} week(s)"
    )

    for p in subtitle.text_frame.paragraphs:
        p.font.size = Pt(22)
        p.font.color.rgb = RGBColor(*template["text"])


def add_bullet_slide(prs, title, bullets, footer, template):
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    set_background(slide, template)

    slide.shapes.title.text = clean_text(title)
    style_title(slide.shapes.title, template)

    body = slide.placeholders[1]
    body.text = ""

    for bullet in bullets:
        p = body.text_frame.add_paragraph()
        p.text = clean_text(bullet)
        p.font.size = Pt(template["font_size"])
        p.font.color.rgb = RGBColor(*template["text"])
        p.level = 0

    add_footer(slide, footer, template)


def add_module_intro(prs, module, template):
    bullets = [
        f"Lesson: {module.get('lesson_title', '')}",
        f"Estimated Duration: {module.get('estimated_duration_minutes', '')} minutes"
    ]

    topics = module.get("topics_covered", [])
    if topics:
        bullets.append("Topics: " + ", ".join(topics[:4]))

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

    bullets = compress_content_to_bullets(summary, template)

    add_bullet_slide(
        prs,
        "Lesson Summary",
        bullets,
        module.get("lesson_title", ""),
        template
    )


def add_practice_slide(prs, module, template):
    tasks = module.get("practice_tasks", [])
    if not tasks:
        return

    bullets = [trim_words(task, template["max_words_per_bullet"]) for task in tasks[:template["max_bullets"]]]

    add_bullet_slide(
        prs,
        "Practice Tasks",
        bullets,
        module.get("lesson_title", ""),
        template
    )


def generate_slides():
    with open(INPUT_FILE, "r", encoding="utf-8") as f:
        course = json.load(f)

    audience = course.get("audience", "Beginner")
    template = get_template(audience)

    prs = Presentation()
    prs.slide_width = Inches(13.33)
    prs.slide_height = Inches(7.5)

    add_title_slide(prs, course, template)

    for module in course.get("modules", []):
        add_module_intro(prs, module, template)

        for section in module.get("lesson_sections", []):
            section_title = section.get("section_title", "Section")
            section_content = section.get("content", "")

            bullets = compress_content_to_bullets(section_content, template)

            add_bullet_slide(
                prs,
                section_title,
                bullets,
                module.get("lesson_title", ""),
                template
            )

        add_summary_slide(prs, module, template)
        add_practice_slide(prs, module, template)

    prs.save(OUTPUT_FILE)
    print(f"Compressed slide deck generated: {OUTPUT_FILE}")


if __name__ == "__main__":
    generate_slides()