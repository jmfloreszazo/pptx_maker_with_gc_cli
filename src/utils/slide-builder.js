/**
 * Builds PowerPoint presentations using pptxgenjs.
 * Can insert into active PowerPoint (via Office.js) or download as .pptx file.
 */
import PptxGenJS from "pptxgenjs";

export async function buildPresentation(slides, options = {}) {
  const { addTitleSlide = true } = options;

  const pptx = new PptxGenJS();
  pptx.layout = "LAYOUT_WIDE";
  pptx.author = "PPTX Maker";

  for (let i = 0; i < slides.length; i++) {
    const slideData = slides[i];

    if (slideData.type === "title" && addTitleSlide && i === 0) {
      addTitleSlideToPresentation(pptx, slideData);
    } else {
      addContentSlideToPresentation(pptx, slideData);
    }
  }

  // Try to insert into active PowerPoint presentation, otherwise download
  try {
    if (typeof PowerPoint !== "undefined" && typeof Office !== "undefined") {
      const base64 = await pptx.write({ outputType: "base64" });
      await PowerPoint.run(async (context) => {
        context.presentation.insertSlidesFromBase64(base64);
        await context.sync();
      });
      return;
    }
  } catch (e) {
    console.warn("No se pudo insertar en PowerPoint, descargando archivo:", e.message);
  }

  // Fallback: download as .pptx file
  await pptx.writeFile({ fileName: "presentacion.pptx" });
}

function addTitleSlideToPresentation(pptx, slideData) {
  const slide = pptx.addSlide();
  slide.background = { color: "0078D4" };

  // Title
  slide.addText(slideData.title || "Presentación", {
    x: 0.5,
    y: 1.5,
    w: "90%",
    h: 1.5,
    fontSize: 40,
    fontFace: "Segoe UI",
    color: "FFFFFF",
    bold: true,
    align: "center",
    valign: "middle",
  });

  // Subtitle from bullets
  if (slideData.bullets.length > 0) {
    slide.addText(slideData.bullets.join("\n"), {
      x: 0.5,
      y: 3.5,
      w: "90%",
      h: 1,
      fontSize: 20,
      fontFace: "Segoe UI",
      color: "D0E8FF",
      align: "center",
      valign: "top",
    });
  }

  // Notes
  if (slideData.notes) {
    slide.addNotes(slideData.notes);
  }
}

function addContentSlideToPresentation(pptx, slideData) {
  const slide = pptx.addSlide();
  slide.background = { color: "FFFFFF" };

  // Title bar
  if (slideData.title) {
    slide.addShape(pptx.ShapeType.rect, {
      x: 0,
      y: 0,
      w: "100%",
      h: 0.9,
      fill: { color: "0078D4" },
    });

    slide.addText(slideData.title, {
      x: 0.5,
      y: 0.1,
      w: "90%",
      h: 0.7,
      fontSize: 28,
      fontFace: "Segoe UI",
      color: "FFFFFF",
      bold: true,
      valign: "middle",
    });
  }

  // Bullets
  if (slideData.bullets.length > 0) {
    const bulletRows = slideData.bullets.map((b) => ({
      text: b,
      options: {
        fontSize: 18,
        fontFace: "Segoe UI",
        color: "333333",
        bullet: { code: "2022", color: "0078D4" },
        paraSpaceAfter: 8,
      },
    }));

    slide.addText(bulletRows, {
      x: 0.5,
      y: 1.2,
      w: "90%",
      h: 4,
      valign: "top",
    });
  }

  // Notes
  if (slideData.notes) {
    slide.addNotes(slideData.notes);
  }
}
