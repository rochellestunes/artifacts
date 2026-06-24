import json
import re
import random


INPUT_FILE = "course.json"
OUTPUT_FILE = "course_mcqs.json"


DIFFICULTY_SETTINGS = {
    "Beginner": {
        "difficulty": "easy",
        "questions_per_section": 2
    },
    "Intermediate": {
        "difficulty": "medium",
        "questions_per_section": 3
    },
    "Advanced": {
        "difficulty": "hard",
        "questions_per_section": 4
    }
}


COMMON_DISTRACTORS = [
    "HTML",
    "CSS",
    "Database",
    "Compiler",
    "Operating System",
    "Algorithm",
    "Browser",
    "Framework",
    "Server",
    "Function",
    "Variable",
    "Network"
]


STOPWORDS = {
    "because", "through", "should", "which", "their", "about",
    "these", "those", "where", "there", "using", "while",
    "with", "from", "that", "this", "will", "also",
    "into", "your", "they", "have", "been"
}


def clean_text(text):
    return re.sub(r"\s+", " ", str(text)).strip()


def split_sentences(text):
    return re.split(r"(?<=[.!?])\s+", clean_text(text))


def get_difficulty_settings(audience):
    return DIFFICULTY_SETTINGS.get(audience, DIFFICULTY_SETTINGS["Beginner"])


def extract_keywords(sentence):
    words = re.findall(r"\b[A-Za-z][A-Za-z0-9.+#-]*\b", sentence)

    keywords = []

    for word in words:
        clean_word = word.strip()

        if len(clean_word) < 5:
            continue

        if clean_word.lower() in STOPWORDS:
            continue

        if clean_word not in keywords:
            keywords.append(clean_word)

    return keywords


def create_fill_blank_mcq(sentence, section_title, module_title, audience):
    keywords = extract_keywords(sentence)

    if not keywords:
        return None

    correct_answer = keywords[0]

    question_text = sentence.replace(correct_answer, "______", 1)

    distractors = random.sample(COMMON_DISTRACTORS, 3)

    options = distractors + [correct_answer]
    random.shuffle(options)

    settings = get_difficulty_settings(audience)

    return {
        "question_type": "fill_in_the_blank",
        "question": f"Fill in the blank: {question_text}",
        "options": options,
        "correct_answer": correct_answer,
        "difficulty": settings["difficulty"],
        "source_module": module_title,
        "source_section": section_title
    }


def create_concept_mcq(section_title, section_content, module_title, audience):
    first_sentence = split_sentences(section_content)[0]

    settings = get_difficulty_settings(audience)

    options = [
        "A key concept explained in this section",
        "An unrelated programming syntax rule",
        "A hardware installation process",
        "A network security protocol"
    ]

    return {
        "question_type": "concept_based",
        "question": f"What is the main idea of '{section_title}'?",
        "options": options,
        "correct_answer": "A key concept explained in this section",
        "difficulty": settings["difficulty"],
        "source_module": module_title,
        "source_section": section_title,
        "explanation": first_sentence
    }


def generate_mcqs(course):
    mcqs = []

    audience = course.get("audience", "Beginner")
    settings = get_difficulty_settings(audience)

    for module in course.get("modules", []):
        module_title = module.get("module_title", "")

        for section in module.get("lesson_sections", []):
            section_title = section.get("section_title", "")
            section_content = section.get("content", "")

            if not section_content:
                continue

            section_questions = []

            concept_question = create_concept_mcq(
                section_title,
                section_content,
                module_title,
                audience
            )

            section_questions.append(concept_question)

            sentences = split_sentences(section_content)

            for sentence in sentences:
                if len(sentence.split()) < 8:
                    continue

                mcq = create_fill_blank_mcq(
                    sentence,
                    section_title,
                    module_title,
                    audience
                )

                if mcq:
                    section_questions.append(mcq)

                if len(section_questions) >= settings["questions_per_section"]:
                    break

            mcqs.extend(section_questions)

    return mcqs


def main():
    with open(INPUT_FILE, "r", encoding="utf-8") as file:
        course = json.load(file)

    mcqs = generate_mcqs(course)

    output = {
        "course_id": course.get("course_id"),
        "course_name": course.get("course_name"),
        "audience": course.get("audience"),
        "total_questions": len(mcqs),
        "mcqs": mcqs
    }

    with open(OUTPUT_FILE, "w", encoding="utf-8") as file:
        json.dump(output, file, indent=4)

    print(f"MCQs generated successfully: {OUTPUT_FILE}")


if __name__ == "__main__":
    main()