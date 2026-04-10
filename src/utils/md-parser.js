/**
 * Parses Markdown content into a structured array of slides.
 *
 * Rules:
 * - # (h1) → Presentation title (first slide)
 * - ## (h2) → New slide title
 * - ### (h3) → Sub-heading within current slide
 * - Bullet points (- or *) → Slide bullets
 * - Numbered lists (1. 2. 3.) → Slide bullets
 * - > blockquote → Speaker notes
 * - ![alt](url) → Image reference
 * - --- → Slide break (alternative to ##)
 */

export function parseMarkdownToSlides(markdown) {
  const lines = markdown.split("\n");
  const slides = [];
  let currentSlide = null;

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];
    const trimmed = line.trim();

    // Skip empty lines
    if (!trimmed) continue;

    // --- Horizontal rule = slide separator ---
    if (/^-{3,}$/.test(trimmed) || /^\*{3,}$/.test(trimmed)) {
      if (currentSlide) {
        slides.push(currentSlide);
        currentSlide = null;
      }
      continue;
    }

    // --- H1: Presentation title slide ---
    const h1Match = trimmed.match(/^#\s+(.+)$/);
    if (h1Match) {
      if (currentSlide) slides.push(currentSlide);
      currentSlide = createSlide(h1Match[1], "title");
      continue;
    }

    // --- H2: New content slide ---
    const h2Match = trimmed.match(/^##\s+(.+)$/);
    if (h2Match) {
      if (currentSlide) slides.push(currentSlide);
      currentSlide = createSlide(h2Match[1], "content");
      continue;
    }

    // --- H3: Sub-heading in current slide ---
    const h3Match = trimmed.match(/^###\s+(.+)$/);
    if (h3Match) {
      if (!currentSlide) currentSlide = createSlide(h3Match[1], "content");
      else currentSlide.bullets.push(`[${h3Match[1]}]`);
      continue;
    }

    // --- Blockquote: Speaker notes ---
    const quoteMatch = trimmed.match(/^>\s*(.+)$/);
    if (quoteMatch) {
      if (!currentSlide) currentSlide = createSlide("", "content");
      currentSlide.notes = (currentSlide.notes ? currentSlide.notes + "\n" : "") + quoteMatch[1];
      continue;
    }

    // --- Image ---
    const imgMatch = trimmed.match(/^!\[([^\]]*)\]\(([^)]+)\)$/);
    if (imgMatch) {
      if (!currentSlide) currentSlide = createSlide("", "content");
      currentSlide.images.push({ alt: imgMatch[1], url: imgMatch[2] });
      continue;
    }

    // --- Bullets (- or *) ---
    const bulletMatch = trimmed.match(/^[-*]\s+(.+)$/);
    if (bulletMatch) {
      if (!currentSlide) currentSlide = createSlide("", "content");
      currentSlide.bullets.push(cleanInlineMarkdown(bulletMatch[1]));
      continue;
    }

    // --- Numbered list ---
    const numMatch = trimmed.match(/^\d+\.\s+(.+)$/);
    if (numMatch) {
      if (!currentSlide) currentSlide = createSlide("", "content");
      currentSlide.bullets.push(cleanInlineMarkdown(numMatch[1]));
      continue;
    }

    // --- Plain text: add as bullet ---
    if (currentSlide) {
      currentSlide.bullets.push(cleanInlineMarkdown(trimmed));
    }
  }

  // Push last slide
  if (currentSlide) slides.push(currentSlide);

  return slides;
}

function createSlide(title, type) {
  return {
    title: cleanInlineMarkdown(title),
    type, // "title" or "content"
    bullets: [],
    notes: "",
    images: [],
  };
}

function cleanInlineMarkdown(text) {
  return text
    .replace(/\*\*(.+?)\*\*/g, "$1")   // bold
    .replace(/\*(.+?)\*/g, "$1")        // italic
    .replace(/__(.+?)__/g, "$1")        // bold alt
    .replace(/_(.+?)_/g, "$1")          // italic alt
    .replace(/`(.+?)`/g, "$1")          // inline code
    .replace(/\[([^\]]+)\]\([^)]+\)/g, "$1") // links → text only
    .trim();
}
