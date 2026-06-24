const pptxgen = require("pptxgenjs");
const fs = require("fs");

const lesson = JSON.parse(fs.readFileSync("lesson.json", "utf8"));

const pptx = new pptxgen();
pptx.layout = "LAYOUT_WIDE";

function addTitleSlide() {
  let slide = pptx.addSlide();
  slide.background = { color: "FFFFFF" };

  slide.addText(lesson.module_title, {
    x: 0.7, y: 1.2, w: 11, h: 0.4,
    fontSize: 18, color: "2563EB", bold: true
  });

  slide.addText(lesson.lesson_title, {
    x: 0.7, y: 1.8, w: 11.5, h: 0.8,
    fontSize: 42, bold: true, color: "111827"
  });

  slide.addText(`Duration: ${lesson.estimated_duration_minutes} minutes`, {
    x: 0.7, y: 3.0, w: 8, h: 0.4,
    fontSize: 16, color: "6B7280"
  });
}

function addObjectivesSlide() {
  let slide = pptx.addSlide();

  slide.addText("What you will learn", {
    x: 0.7, y: 0.6, w: 11, h: 0.6,
    fontSize: 32, bold: true, color: "111827"
  });

  slide.addText(
    lesson.learning_objectives.map(obj => `• ${obj}`).join("\n"),
    {
      x: 1.0, y: 1.6, w: 11, h: 4,
      fontSize: 21, color: "374151", breakLine: true
    }
  );
}

function addSectionSlide(section) {
  let slide = pptx.addSlide();

  slide.addText(section.section_title, {
    x: 0.7, y: 0.6, w: 11.5, h: 0.6,
    fontSize: 31, bold: true, color: "111827"
  });

  slide.addText(section.section_type.toUpperCase(), {
    x: 0.7, y: 1.35, w: 4, h: 0.3,
    fontSize: 11, bold: true, color: "2563EB"
  });

  slide.addShape(pptx.ShapeType.roundRect, {
    x: 0.7, y: 1.9, w: 11.8, h: 3.8,
    fill: { color: "F3F4F6" },
    line: { color: "E5E7EB" }
  });

  slide.addText(section.content, {
    x: 1.05, y: 2.25, w: 11.1, h: 3.1,
    fontSize: 20, color: "111827",
    fit: "shrink"
  });
}

function addSummarySlide() {
  let slide = pptx.addSlide();

  slide.addText("Summary", {
    x: 0.7, y: 0.6, w: 11, h: 0.6,
    fontSize: 32, bold: true, color: "111827"
  });

  slide.addText(lesson.summary, {
    x: 0.8, y: 1.5, w: 11.5, h: 1.6,
    fontSize: 20, color: "374151",
    fit: "shrink"
  });

  slide.addText("Practice Tasks", {
    x: 0.8, y: 3.5, w: 6, h: 0.4,
    fontSize: 24, bold: true, color: "2563EB"
  });

  slide.addText(
    lesson.practice_tasks.map(task => `• ${task}`).join("\n"),
    {
      x: 1.0, y: 4.1, w: 11, h: 2,
      fontSize: 17, color: "374151"
    }
  );
}

addTitleSlide();
addObjectivesSlide();

lesson.lesson_sections.forEach(section => {
  addSectionSlide(section);
});

addSummarySlide();

pptx.writeFile({ fileName: "generated_lesson_slides.pptx" });