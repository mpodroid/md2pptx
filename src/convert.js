import { mkdir, stat, writeFile } from "node:fs/promises";
import path from "node:path";
import { loadImage, shortSrc } from "./images.js";
import { renderMarkdown } from "./markdown.js";
import { measureMarkdown } from "./measure.js";
import { readPptx } from "./read.js";
import { writePptx } from "./write.js";

export class ConversionError extends Error {
  constructor(message) {
    super(message);
    this.name = "ConversionError";
  }
}

export async function convertMarkdown(markdownPath, pptxPath, { sans = "Arial", mono = "Consolas", html = false, themeSet = [] } = {}) {
  const source = path.resolve(markdownPath);
  const output = path.resolve(pptxPath || withPptxSuffix(source));
  let info;
  try {
    info = await stat(source);
  } catch {
    throw new ConversionError(`No such file: ${source}`);
  }
  if (!info.isFile()) throw new ConversionError(`No such file: ${source}`);
  if (output === source) throw new ConversionError("Output path must be different from the source.");

  let payload;
  try {
    payload = await measureMarkdown(source, { html, themeSet });
  } catch (error) {
    throw new ConversionError(error.message || "Could not measure the Markdown.");
  }
  const content = await toContent(payload);
  const warnings = unique([...content.warnings, ...(await writePptx(content, output, { sans, mono }))]);
  return { output, slides: content.slides.length, warnings };
}

async function toContent(payload) {
  const warnings = (payload.warnings || []).map((item) => String(item));
  const slides = [];
  for (const raw of payload.slides || []) slides.push(await toSlide(raw, warnings));
  if (!slides.length) throw new ConversionError("Marp did not render any slides.");
  return {
    width: Number(payload.width),
    height: Number(payload.height),
    slides,
    warnings,
  };
}

async function toSlide(raw, warnings) {
  const vectors = (raw.shapes || []).map(toVector);
  const pictures = [];
  for (const image of raw.images || []) {
    const picture = await toPicture(image, warnings);
    if (picture) pictures.push(picture);
  }
  const lines = (raw.runs || []).filter((run) => String(run.text || "").trim()).map(toLine);
  const lists = (raw.lists || []).map(toList).filter((list) => list.items.length);
  const blocks = (raw.blocks || []).map(toBlock).filter((block) => block.lines.length);
  return {
    background: rgb(raw.background) || [255, 255, 255],
    vectors,
    pictures,
    lines,
    lists,
    blocks,
    notes: String(raw.notes || ""),
  };
}

function toVector(shape) {
  const x = Number(shape.x);
  const y = Number(shape.y);
  const w = Math.max(0.2, Number(shape.w));
  const h = Math.max(0.2, Number(shape.h));
  const kind = ["rect", "roundrect", "ellipse", "line"].includes(shape.kind) ? shape.kind : "rect";
  return {
    kind,
    box: [x, y, x + w, y + h],
    fill: rgb(shape.fill),
    stroke: rgb(shape.stroke),
    strokeWidth: Number(shape.strokeWidth || 0),
    radius: Number(shape.radius || 0),
    opacity: shape.opacity == null ? 1 : Number(shape.opacity),
  };
}

async function toPicture(image, warnings) {
  const src = String(image.src || "");
  let data;
  try {
    data = await loadImage(src);
  } catch {
    warnings.push(`Skipped an image that could not be read (${shortSrc(src)}).`);
    return null;
  }
  if (!data) {
    warnings.push(`Skipped an image that could not be read (${shortSrc(src)}).`);
    return null;
  }
  const crop = image.crop || [0, 0, 0, 0];
  return {
    data,
    x: Number(image.x),
    y: Number(image.y),
    w: Math.max(0.2, Number(image.w)),
    h: Math.max(0.2, Number(image.h)),
    crop: [0, 1, 2, 3].map((index) => Number(crop[index] || 0)),
    behind: Boolean(image.behind),
  };
}

function toList(raw) {
  const items = [];
  for (const item of raw.items || []) {
    const lines = [];
    for (const line of item.lines || []) {
      const runs = (line.runs || []).filter((run) => String(run.text || "").trim()).map(toRun);
      if (runs.length) lines.push({ baseline: Number(line.baseline), runs });
    }
    if (!lines.length) continue;
    items.push({
      markerX: Number(item.markerX),
      contentX: Number(item.contentX),
      lines,
    });
  }
  return { marker: String(raw.marker || "disc"), color: rgb(raw.color) || [0, 0, 0], items };
}

function toBlock(raw) {
  const lines = [];
  for (const line of raw.lines || []) {
    const runs = (line.runs || []).filter((run) => String(run.text || "") !== "").map(toRun);
    if (runs.length) lines.push({ baseline: Number(line.baseline), runs });
  }
  const block = { kind: String(raw.kind || "p"), lines };
  if (raw.align === "center" || raw.align === "right" || raw.align === "justify") block.align = raw.align;
  const frameX = Number(raw.frame?.x);
  const frameW = Number(raw.frame?.w);
  if (Number.isFinite(frameX) && Number.isFinite(frameW) && frameW > 1) block.frame = { x: frameX, w: frameW };
  return block;
}

function toRun(run) {
  const x = Number(run.x);
  const w = Math.max(0.5, Number(run.w));
  return {
    text: String(run.text),
    size: Number(run.size),
    color: rgb(run.color) || [0, 0, 0],
    bold: Boolean(run.bold),
    italic: Boolean(run.italic),
    mono: Boolean(run.mono),
    family: String(run.family || ""),
    x0: x,
    x1: x + w,
    link: run.href ? String(run.href) : null,
    highlight: rgb(run.highlight),
  };
}

function toLine(run) {
  const textRun = toRun(run);
  const y = Number(run.y || 0);
  const h = Math.max(0.5, Number(run.h || textRun.size));
  return {
    runs: [textRun],
    baseline: Number(run.baseline),
    size: textRun.size,
    mono: textRun.mono,
    bbox: [textRun.x0, y, textRun.x1, y + h],
    link: run.href ? String(run.href) : null,
  };
}

function rgb(value) {
  if (!Array.isArray(value) || value.length < 3) return null;
  return value.slice(0, 3).map((part) => Math.max(0, Math.min(255, Math.round(Number(part)))));
}

export async function convertPptx(pptxPath, markdownPath) {
  const source = path.resolve(pptxPath);
  const output = path.resolve(markdownPath || withMdSuffix(source));
  let info;
  try {
    info = await stat(source);
  } catch {
    throw new ConversionError(`No such file: ${source}`);
  }
  if (!info.isFile()) throw new ConversionError(`No such file: ${source}`);
  if (output === source) throw new ConversionError("Output path must be different from the source.");

  let deck;
  try {
    deck = await readPptx(source);
  } catch (error) {
    throw new ConversionError(error.message || "Could not read the PowerPoint file.");
  }
  const mediaPrefix = `${path.basename(output, path.extname(output))}-media`;
  const rendered = renderMarkdown(deck, { mediaPrefix });
  await mkdir(path.dirname(output), { recursive: true });
  for (const image of rendered.images) {
    const file = path.join(path.dirname(output), image.path);
    await mkdir(path.dirname(file), { recursive: true });
    await writeFile(file, image.bytes);
  }
  await writeFile(output, rendered.markdown);
  return { output, slides: deck.slides.length, warnings: unique(deck.warnings) };
}

function withPptxSuffix(filePath) {
  const extension = path.extname(filePath);
  return extension ? filePath.slice(0, -extension.length) + ".pptx" : `${filePath}.pptx`;
}

function withMdSuffix(filePath) {
  const extension = path.extname(filePath);
  return extension ? filePath.slice(0, -extension.length) + ".md" : `${filePath}.md`;
}

function unique(warnings) {
  const seen = [];
  for (const warning of warnings) {
    if (!seen.includes(warning)) seen.push(warning);
  }
  return seen;
}
