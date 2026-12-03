const DEFAULT_WIDTH = 1280;
const DEFAULT_HEIGHT = 720;

export function renderMarkdown(deck, { mediaPrefix = "media" } = {}) {
  const images = [];
  const seen = new Map();
  const slides = deck.slides.map((slide) => renderSlide(slide, deck, mediaPrefix, images, seen));
  const front = ["---", "marp: true"];
  if (deck.widthPx !== DEFAULT_WIDTH || deck.heightPx !== DEFAULT_HEIGHT) {
    front.push(`size: ${deck.widthPx}px ${deck.heightPx}px`);
  }
  front.push("---", "");
  return { markdown: `${front.join("\n")}\n${slides.join("\n---\n\n")}\n`, images };
}

function renderSlide(slide, deck, mediaPrefix, images, seen) {
  const parts = [];
  if (slide.background) parts.push(`<!-- _backgroundColor: #${slide.background.toLowerCase()} -->`);
  if (slide.color) parts.push(`<!-- _color: #${slide.color.toLowerCase()} -->`);
  for (const heading of slide.headings) parts.push(renderHeading(heading));
  const state = { bullet: false, kind: null, counters: [] };
  for (const block of slide.blocks) {
    const piece = block.kind === "image"
      ? renderImage(block, deck, mediaPrefix, images, seen)
      : renderParagraphs(block.paragraphs, state);
    if (piece) parts.push(piece);
  }
  if (slide.notes) parts.push(renderNotes(slide.notes));
  if (!parts.length) parts.push("<!-- -->");
  return parts.join("\n\n");
}

function renderHeading(heading) {
  const text = heading.paragraphs
    .map((paragraph) => paragraph.lines.map((line) => renderRuns(line.map((run) => ({ ...run, bold: false })))).join("<br>"))
    .join("<br>");
  return `${"#".repeat(heading.level)} ${text}`;
}

function renderParagraphs(paragraphs, state) {
  const lines = [];
  for (const paragraph of paragraphs) {
    const piece = renderParagraph(paragraph, state);
    if (!piece) continue;
    const sameList = state.bullet && paragraph.bullet && state.kind === paragraph.bullet;
    if (lines.length && !sameList) lines.push("");
    lines.push(piece);
    state.bullet = Boolean(paragraph.bullet);
    state.kind = paragraph.bullet;
    if (paragraph.bullet !== "ol") state.counters = [];
  }
  return lines.join("\n");
}

function renderParagraph(paragraph, state) {
  if (allMono(paragraph) && !paragraph.bullet) return fence(paragraph.lines);
  const body = paragraph.lines.map((line) => renderRuns(line)).join("<br>");
  if (!paragraph.bullet) return guardLine(body);
  const indent = "  ".repeat(paragraph.level || 0);
  const marker = paragraph.bullet === "ol" ? `${nextNumber(paragraph, state)}. ` : "- ";
  return `${indent}${marker}${body}`;
}

function nextNumber(paragraph, state) {
  const level = paragraph.level || 0;
  const number = paragraph.startAt || (state.counters[level] || 0) + 1;
  state.counters[level] = number + 1;
  state.counters.length = level + 1;
  return number;
}

function allMono(paragraph) {
  const runs = paragraph.lines.flat();
  return runs.length > 0 && runs.every((run) => run.mono);
}

function fence(lines) {
  const body = lines.map((line) => line.map((run) => run.text).join("")).join("\n");
  const longest = body.match(/`+/g)?.reduce((max, run) => Math.max(max, run.length), 0) || 0;
  const ticks = "`".repeat(Math.max(3, longest + 1));
  return `${ticks}\n${body}\n${ticks}`;
}

function renderRuns(runs) {
  return mergeRuns(runs).map(wrapRun).join("");
}

function mergeRuns(runs) {
  const merged = [];
  for (const run of runs) {
    const previous = merged.at(-1);
    if (previous && previous.bold === run.bold && previous.italic === run.italic && previous.mono === run.mono && previous.link === run.link) {
      previous.text += run.text;
    } else {
      merged.push({ ...run });
    }
  }
  return merged;
}

function wrapRun(run) {
  let body = run.mono ? codeSpan(run.text) : escapePlain(run.text);
  if (!run.mono && run.italic) body = `*${body}*`;
  if (!run.mono && run.bold) body = `**${body}**`;
  if (run.link) body = `[${body}](${run.link})`;
  return body;
}

function codeSpan(text) {
  const longest = text.match(/`+/g)?.reduce((max, run) => Math.max(max, run.length), 0) || 0;
  const ticks = "`".repeat(longest + 1);
  const padded = text.startsWith("`") || text.endsWith("`") ? ` ${text} ` : text;
  return `${ticks}${padded}${ticks}`;
}

function escapePlain(text) {
  return text.replace(/\\/g, "\\\\").replace(/([*_`[\]])/g, "\\$1");
}

function guardLine(text) {
  if (/^(#{1,6} |> ?|[-+*] |\d+\. )/.test(text)) return `\\${text}`;
  return text;
}

function renderImage(image, deck, mediaPrefix, images, seen) {
  let href = seen.get(image.source);
  if (!href) {
    const name = `image${seen.size + 1}.${image.ext}`;
    href = `${encodeSegment(mediaPrefix)}/${encodeSegment(name)}`;
    seen.set(image.source, href);
    images.push({ path: `${mediaPrefix}/${name}`, bytes: image.bytes });
  }
  const full = image.w >= deck.widthEmu * 0.85 && image.h >= deck.heightEmu * 0.85;
  if (full) return `![bg](${href})`;
  const alt = image.alt ? escapePlain(image.alt).replace(/]/g, "\\]") : "";
  return `![${alt}](${href})`;
}

function renderNotes(notes) {
  const safe = notes.replace(/--/g, "- -");
  return `<!--\n${safe}\n-->`;
}

function encodeSegment(value) {
  return encodeURIComponent(value).replace(/[!'()*]/g, (char) => `%${char.charCodeAt(0).toString(16).toUpperCase()}`);
}
