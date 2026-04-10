/**
 * Builds PowerPoint slides using the Office.js API.
 * Takes the parsed slide structure and creates actual slides in the active presentation.
 */

export async function buildPresentation(slides, options = {}) {
  const { addTitleSlide = true } = options;

  await PowerPoint.run(async (context) => {
    const presentation = context.presentation;
    presentation.load("slides");
    await context.sync();

    for (let i = 0; i < slides.length; i++) {
      const slideData = slides[i];

      // Add a new slide
      presentation.slides.add();
      await context.sync();

      // Reload slides collection to get the new slide
      presentation.load("slides");
      await context.sync();

      const slide = presentation.slides.getItemAt(
        presentation.slides.items.length - 1
      );
      slide.load("shapes");
      await context.sync();

      // Build the slide content as OOXML
      if (slideData.type === "title" && addTitleSlide && i === 0) {
        await insertTitleSlide(slide, slideData, context);
      } else {
        await insertContentSlide(slide, slideData, context);
      }
    }

    // Delete the initial empty slide if we added new ones
    if (slides.length > 0) {
      presentation.load("slides");
      await context.sync();
      if (presentation.slides.items.length > slides.length) {
        presentation.slides.getItemAt(0).delete();
        await context.sync();
      }
    }
  });
}

async function insertTitleSlide(slide, slideData, context) {
  // Use setSelectedDataAsync for inserting text into shapes
  // For title slides, insert title and subtitle content
  const titleXml = buildTitleSlideXml(slideData.title, slideData.bullets.join("\n"));

  slide.shapes.addTextBox(titleXml.title, {
    left: 50,
    top: 100,
    width: 600,
    height: 80,
  });
  await context.sync();

  if (slideData.bullets.length > 0) {
    slide.shapes.addTextBox(slideData.bullets.join("\n"), {
      left: 50,
      top: 200,
      width: 600,
      height: 60,
    });
    await context.sync();
  }
}

async function insertContentSlide(slide, slideData, context) {
  // Add title text box
  if (slideData.title) {
    const titleShape = slide.shapes.addTextBox(slideData.title);
    titleShape.left = 30;
    titleShape.top = 20;
    titleShape.width = 640;
    titleShape.height = 50;
    titleShape.textFrame.textRange.font.size = 28;
    titleShape.textFrame.textRange.font.bold = true;
    titleShape.textFrame.textRange.font.color = "#0078D4";
    await context.sync();
  }

  // Add bullets text box
  if (slideData.bullets.length > 0) {
    const bulletText = slideData.bullets.map((b) => `• ${b}`).join("\n");
    const bodyShape = slide.shapes.addTextBox(bulletText);
    bodyShape.left = 30;
    bodyShape.top = 90;
    bodyShape.width = 640;
    bodyShape.height = 350;
    bodyShape.textFrame.textRange.font.size = 18;
    bodyShape.textFrame.textRange.font.color = "#333333";
    await context.sync();
  }

  // Add speaker notes if present
  if (slideData.notes) {
    // Notes API: slide.notesPage not yet broadly available,
    // store as a small text box at the bottom as fallback
    const notesShape = slide.shapes.addTextBox(`📝 ${slideData.notes}`);
    notesShape.left = 30;
    notesShape.top = 460;
    notesShape.width = 640;
    notesShape.height = 30;
    notesShape.textFrame.textRange.font.size = 10;
    notesShape.textFrame.textRange.font.color = "#999999";
    await context.sync();
  }
}

function buildTitleSlideXml(title, subtitle) {
  return {
    title: title || "Presentación",
    subtitle: subtitle || "",
  };
}
