import json
import re
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor


INPUT_FILE = "course.json"
OUTPUT_FILE = "course_slides_clean.pptx"


DEFAULT_TEMPLATE = {
    "bg": (28, 32, 40),
    "title": (230, 235, 245),
    "text": (220, 220, 220),
    "accent": (90, 180, 255),
    "font_size": 17,
    "title_size": 30,
    "max_bullets": 8,
    "max_words_per_bullet": 50
}


def clean_text(text):
    return re.sub(r"\s+", " ", str(text)).strip()


def split_sentences(text):
    return [
        s.strip()
        for s in re.split(r"(?<=[.!?])\s+", clean_text(text))
        if s.strip()
    ]


def shorten_sentence(sentence, max_words):
    """
    Shortens long sentences without adding trailing dots.
    Keeps the bullet readable and complete-looking.
    """
    words = clean_text(sentence).split()

    if len(words) <= max_words:
        return clean_text(sentence)

    shortened = " ".join(words[:max_words])

    # Remove dangling connector words from the end
    dangling_words = {
        "and", "or", "to", "of", "in", "for", "with",
        "that", "which", "where", "from", "as", "by"
    }

    while shortened.split() and shortened.split()[-1].lower() in dangling_words:
        shortened = " ".join(shortened.split()[:-1])

    return shortened


def content_to_bullets(content, template):
    sentences = split_sentences(content)
    bullets = []

    for sentence in sentences:
        if len(bullets) >= template["max_bullets"]:
            break

        if len(sentence.split()) < 5:
            continue

        bullet = shorten_sentence(sentence, template["max_words_per_bullet"])
        bullets.append(bullet)

    return bullets if bullets else ["Key concept overview"]


def set_background(slide, template):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(*template["bg"])


def style_title(shape, template):
    p = shape.text_frame.paragraphs[0]
    p.font.size = Pt(template["title_size"])
    p.font.bold = True
    p.font.color.rgb = RGBColor(*template["title"])


def add_footer(slide, text, template):
    box = slide.shapes.add_textbox(
        Inches(0.6),
        Inches(7.05),
        Inches(12.1),
        Inches(0.3)
    )
    tf = box.text_frame
    tf.text = clean_text(text)

    p = tf.paragraphs[0]
    p.font.size = Pt(10)
    p.font.color.rgb = RGBColor(*template["accent"])


def add_title_slide(prs, course, template):
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    set_background(slide, template)

    slide.shapes.title.text = course.get("course_name", "Course")
    style_title(slide.shapes.title, template)

    subtitle = slide.placeholders[1]
    subtitle.text = (
        f"Level: {course.get('audience', '')}\n"
        f"Duration: {course.get('duration_weeks', '')} week(s)"
    )

    for p in subtitle.text_frame.paragraphs:
        p.font.size = Pt(20)
        p.font.color.rgb = RGBColor(*template["text"])


def add_bullet_slide(prs, title, bullets, footer, template):
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    set_background(slide, template)

    slide.shapes.title.text = clean_text(title)
    style_title(slide.shapes.title, template)

    body = slide.placeholders[1]
    body.text = ""

    tf = body.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.1)
    tf.margin_right = Inches(0.1)
    tf.margin_top = Inches(0.1)
    tf.margin_bottom = Inches(0.1)

    for bullet in bullets:
        p = tf.add_paragraph()
        p.text = clean_text(bullet)
        p.level = 0
        p.space_after = Pt(8)

        p.font.size = Pt(template["font_size"])
        p.font.color.rgb = RGBColor(*template["text"])

    add_footer(slide, footer, template)


def add_module_intro_slide(prs, module, template):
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

    bullets = content_to_bullets(summary, template)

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

    bullets = [
        shorten_sentence(task, template["max_words_per_bullet"])
        for task in tasks[:template["max_bullets"]]
    ]

    add_bullet_slide(
        prs,
        "Practice Tasks",
        bullets,
        module.get("lesson_title", ""),
        template
    )


def generate_slides():
    with open(INPUT_FILE, "r", encoding="utf-8") as file:
        course = json.load(file)

    template = DEFAULT_TEMPLATE

    prs = Presentation()
    prs.slide_width = Inches(13.33)
    prs.slide_height = Inches(7.5)

    add_title_slide(prs, course, template)

    for module in course.get("modules", []):
        add_module_intro_slide(prs, module, template)

        for section in module.get("lesson_sections", []):
            section_title = section.get("section_title", "Section")
            section_content = section.get("content", "")

            bullets = content_to_bullets(section_content, template)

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
    print(f"Slides generated successfully: {OUTPUT_FILE}")


if __name__ == "__main__":
    generate_slides()