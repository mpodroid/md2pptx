import { readFile } from "node:fs/promises";
import path from "node:path";
import JSZip from "jszip";
import { elements, first, parseXml, textOf } from "./xml.js";

const SKIP_PLACEHOLDER = new Set(["dt", "ftr", "sldNum", "hdr", "sldImg"]);
const MONO = /mono|menlo|monaco|consolas|courier|cascadia|inconsolata|jetbrains|source code/i;
const WEB_IMAGE = new Set(["png", "jpg", "jpeg", "gif", "webp", "svg"]);

export async function readPptx(filePath) {
  let zip;
  try {
    zip = await JSZip.loadAsync(await readFile(filePath));
  } catch {
    throw new Error("The file is not a PowerPoint file.");
  }
  const presentationFile = zip.file("ppt/presentation.xml");
  if (!presentationFile) throw new Error("The file is not a PowerPoint file.");

  const presentation = parseXml(await presentationFile.async("string"));
  const size = first(presentation, "p:sldSz");
  const widthEmu = integer(size?.attrs.cx) || 12192000;
  const heightEmu = integer(size?.attrs.cy) || 6858000;
  const rels = await relationships(zip, "ppt/presentation.xml");
  const warnings = [];
  const slides = [];
  for (const id of elements(first(presentation, "p:sldIdLst"), "p:sldId")) {
    const rel = rels.get(id.attrs["r:id"]);
    if (!rel) continue;
    const part = resolveTarget("ppt/presentation.xml", rel.target);
    slides.push(await readSlide(zip, part, slides.length + 1, warnings));
  }
  if (!slides.length) throw new Error("The PowerPoint file has no slides.");
  return {
    widthPx: Math.round((widthEmu * 96) / 914400),
    heightPx: Math.round((heightEmu * 96) / 914400),
    widthEmu,
    heightEmu,
    slides,
    warnings,
  };
}

async function readSlide(zip, part, number, warnings) {
  const file = zip.file(part);
  if (!file) throw new Error(`The PowerPoint file is missing ${part}.`);
  const slide = parseXml(await file.async("string"));
  const rels = await relationships(zip, part);
  const canvas = first(slide, "p:cSld");
  const pending = [];
  collect(first(canvas, "p:spTree"), pending, null, zip, part, rels, number, warnings);
  const items = [];
  for (const item of pending) {
    if (item.kind !== "image-file") {
      items.push(item);
      continue;
    }
    const picture = await materializePicture(item, number, warnings);
    if (picture) items.push(picture);
  }
  const headings = [];
  const blocks = [];
  const runs = [];
  for (const item of items) {
    if (item.kind === "heading") headings.push(item);
    else blocks.push(item);
    for (const paragraph of item.paragraphs || []) {
      for (const line of paragraph.lines) runs.push(...line);
    }
  }
  headings.sort(byPosition);
  blocks.sort(byPosition);
  if (headings.length) {
    headings[0].level = 1;
    for (const heading of headings.slice(1)) heading.level = 2;
  }
  return {
    background: backgroundOf(canvas),
    color: sharedColor(runs),
    notes: await notesOf(zip, part, rels),
    headings,
    blocks,
  };
}

function collect(node, items, frame, zip, part, rels, number, warnings) {
  if (!node) return;
  for (const child of node.children || []) {
    if (typeof child === "string") continue;
    if (child.name === "p:sp") {
      const shape = readShape(child, frame, rels);
      if (shape) items.push(shape);
    } else if (child.name === "p:pic") {
      const picture = readPicture(zip, child, frame, part, rels, number, warnings);
      if (picture) items.push(picture);
    } else if (child.name === "p:grpSp") {
      collect(child, items, groupFrame(child, frame), zip, part, rels, number, warnings);
    } else if (child.name === "p:graphicFrame") {
      warnings.push(`Skipped a table or chart on slide ${number}.`);
    } else if (child.name === "mc:AlternateContent") {
      collect(first(child, "mc:Choice") || first(child, "mc:Fallback"), items, frame, zip, part, rels, number, warnings);
    } else if (child.name !== "p:nvGrpSpPr" && child.name !== "p:grpSpPr") {
      collect(child, items, frame, zip, part, rels, number, warnings);
    }
  }
}

function readShape(node, frame, rels) {
  const placeholder = descendant(node, "p:ph");
  const type = placeholder?.attrs.type || "";
  if (SKIP_PLACEHOLDER.has(type)) return null;
  const paragraphs = readParagraphs(first(node, "p:txBody"), rels);
  if (!paragraphs.some(hasText)) return null;
  const box = place(shapeBox(node), frame);
  if (type === "title" || type === "ctrTitle" || type === "subTitle") {
    return { kind: "heading", level: type === "subTitle" ? 2 : 1, paragraphs, ...box };
  }
  return { kind: "text", paragraphs, ...box };
}

function readPicture(zip, node, frame, part, rels, number, warnings) {
  const blip = descendant(node, "a:blip");
  const embed = blip?.attrs["r:embed"];
  if (!embed) {
    if (blip?.attrs["r:link"]) warnings.push(`Skipped a linked picture on slide ${number}.`);
    return null;
  }
  const rel = rels.get(embed);
  const media = rel && resolveTarget(part, rel.target);
  const file = media && zip.file(media);
  if (!file) {
    warnings.push(`Skipped a picture on slide ${number}.`);
    return null;
  }
  const described = pictureAlt(descendant(node, "p:cNvPr")?.attrs.descr || "", media);
  return { kind: "image-file", file, source: media, alt: described, ...place(shapeBox(node), frame) };
}

// pptxgenjs copies the image path into descr when no alt text was set.
// A base64 picture becomes "preencoded.png"; a file picture becomes its path.
function pictureAlt(described, source) {
  const alt = described.trim();
  if (!alt) return "";
  const leaf = alt.split(/[/\\]/).pop();
  if (leaf === path.posix.basename(source || "")) return "";
  if (/^preencoded\.[a-z0-9]+$/i.test(leaf)) return "";
  if (leaf !== alt) return "";
  return alt;
}

async function materializePicture(item, number, warnings) {
  const bytes = await item.file.async("nodebuffer");
  const ext = imageExtension(item.source, bytes);
  if (!ext) {
    warnings.push(`Skipped a picture on slide ${number}.`);
    return null;
  }
  return { kind: "image", bytes, ext, alt: item.alt, source: item.source, x: item.x, y: item.y, w: item.w, h: item.h };
}

function readParagraphs(txBody, rels) {
  if (!txBody) return [];
  return elements(txBody, "a:p").map((paragraph) => readParagraph(paragraph, rels)).filter(hasText);
}

// pptxgenjs repeats `<a:pPr>` inside one paragraph. The first one carries the
// bullet; a later one can say buNone. Only the first paragraph mark counts.
function readParagraph(paragraph, rels) {
  let bullet = null;
  let level = 0;
  let startAt = null;
  let marked = false;
  const lines = [[]];
  for (const child of paragraph.children) {
    if (typeof child === "string") continue;
    if (child.name === "a:pPr" && !marked) {
      marked = true;
      level = integer(child.attrs.lvl) || 0;
      const numbered = first(child, "a:buAutoNum");
      const bulleted = first(child, "a:buChar");
      if (numbered) {
        bullet = "ol";
        startAt = integer(numbered.attrs.startAt);
      } else if (bulleted) {
        bullet = "ul";
      }
    } else if (child.name === "a:br") {
      lines.push([]);
    } else if (child.name === "a:r" || child.name === "a:fld") {
      const run = readRun(child, rels);
      if (run) lines.at(-1).push(run);
    }
  }
  return { bullet, level, startAt, lines };
}

function readRun(node, rels) {
  if (node.name === "a:fld") {
    const type = node.attrs.type || "";
    if (type === "slidenum" || type.includes("datetime")) return null;
  }
  const props = first(node, "a:rPr");
  const text = elements(node, "a:t").map(textOf).join("").replace(/\r\n/g, "\n");
  if (!text) return null;
  return {
    text,
    bold: props?.attrs.b === "1" || props?.attrs.b === "true",
    italic: props?.attrs.i === "1" || props?.attrs.i === "true",
    mono: monoFace(props),
    link: hyperlink(props, rels),
    color: runColor(props),
  };
}

function monoFace(props) {
  if (!props) return false;
  for (const name of ["a:latin", "a:ea", "a:cs"]) {
    const face = first(props, name);
    if (face && MONO.test(face.attrs.typeface || "")) return true;
  }
  return false;
}

function hyperlink(props, rels) {
  const click = props && first(props, "a:hlinkClick");
  const rel = click && rels.get(click.attrs["r:id"]);
  if (!rel || rel.type.includes("slide")) return null;
  const target = rel.target || "";
  if (/^[a-z]+:/i.test(target)) return target;
  return null;
}

function runColor(props) {
  const solid = props && first(props, "a:solidFill");
  const color = solid && first(solid, "a:srgbClr");
  const value = color?.attrs.val;
  return value ? value.toUpperCase().padStart(6, "0") : null;
}

function hasText(paragraph) {
  return paragraph.lines.some((line) => line.some((run) => run.text));
}

async function notesOf(zip, part, rels) {
  const rel = [...rels.values()].find((item) => item.type.includes("notesSlide"));
  if (!rel) return "";
  const notesPart = resolveTarget(part, rel.target);
  const file = zip.file(notesPart);
  if (!file) return "";
  const notes = parseXml(await file.async("string"));
  const shape = collectNotes(notes);
  if (!shape) return "";
  const paragraphs = readParagraphs(first(shape, "p:txBody"), new Map());
  return paragraphs
    .map((paragraph) => paragraph.lines.map((line) => line.map((run) => run.text).join("")).join("\n"))
    .join("\n\n")
    .trim();
}

function collectNotes(notes) {
  const shapes = [];
  walk(notes, (node) => {
    if (node.name === "p:sp") shapes.push(node);
  });
  return shapes.find((shape) => {
    const placeholder = descendant(shape, "p:ph");
    const type = placeholder?.attrs.type || "";
    return type === "body" || (placeholder && !type);
  });
}

function backgroundOf(canvas) {
  const color = descendant(first(canvas, "p:bg"), "a:srgbClr");
  const value = color?.attrs.val?.toUpperCase();
  if (!value || value === "FFFFFF") return null;
  return value.padStart(6, "0");
}

function sharedColor(runs) {
  let color = null;
  for (const run of runs) {
    if (!run.color) return null;
    if (color && color !== run.color) return null;
    color = run.color;
  }
  return color && color !== "000000" ? color : null;
}

function shapeBox(node) {
  const props = first(node, "p:spPr") || first(node, "p:xfrm") || node;
  const xfrm = first(props, "a:xfrm") || first(props, "p:xfrm") || props;
  const off = first(xfrm, "a:off");
  const ext = first(xfrm, "a:ext");
  return {
    x: integer(off?.attrs.x) || 0,
    y: integer(off?.attrs.y) || 0,
    w: integer(ext?.attrs.cx) || 0,
    h: integer(ext?.attrs.cy) || 0,
  };
}

function groupFrame(node, parent) {
  const props = first(node, "p:grpSpPr");
  const xfrm = props && first(props, "a:xfrm");
  const off = xfrm && first(xfrm, "a:off");
  const ext = xfrm && first(xfrm, "a:ext");
  const childOff = xfrm && first(xfrm, "a:chOff");
  const childExt = xfrm && first(xfrm, "a:chExt");
  const frame = {
    x: integer(off?.attrs.x) || 0,
    y: integer(off?.attrs.y) || 0,
    cx: integer(ext?.attrs.cx) || 0,
    cy: integer(ext?.attrs.cy) || 0,
    chx: integer(childOff?.attrs.x) || 0,
    chy: integer(childOff?.attrs.y) || 0,
    chcx: integer(childExt?.attrs.cx) || 0,
    chcy: integer(childExt?.attrs.cy) || 0,
  };
  if (!parent) return frame;
  const placed = place({ x: frame.x, y: frame.y, w: frame.cx, h: frame.cy }, parent);
  return { x: placed.x, y: placed.y, cx: placed.w, cy: placed.h, chx: frame.chx, chy: frame.chy, chcx: frame.chcx, chcy: frame.chcy };
}

function place(box, frame) {
  if (!frame?.chcx || !frame?.chcy) return box;
  const scaleX = frame.cx / frame.chcx;
  const scaleY = frame.cy / frame.chcy;
  return {
    ...box,
    x: frame.x + (box.x - frame.chx) * scaleX,
    y: frame.y + (box.y - frame.chy) * scaleY,
    w: (box.w || 0) * scaleX,
    h: (box.h || 0) * scaleY,
  };
}

function byPosition(a, b) {
  return a.y - b.y || a.x - b.x;
}

async function relationships(zip, part) {
  const relsPart = `${path.posix.dirname(part)}/_rels/${path.posix.basename(part)}.rels`;
  const file = zip.file(relsPart);
  const map = new Map();
  if (!file) return map;
  const xml = parseXml(await file.async("string"));
  for (const rel of elements(xml, "Relationship")) {
    map.set(rel.attrs.Id, { type: rel.attrs.Type || "", target: rel.attrs.Target || "" });
  }
  return map;
}

function resolveTarget(from, target) {
  if (!target) return "";
  if (target.startsWith("/")) return target.replace(/^\/+/, "");
  const resolved = path.posix.normalize(path.posix.join(path.posix.dirname(from), target));
  return resolved.replace(/^\/+/, "");
}

function imageExtension(name, bytes) {
  const ext = path.posix.extname(name).slice(1).toLowerCase();
  if (WEB_IMAGE.has(ext)) return ext === "jpeg" ? "jpg" : ext;
  if (bytes[0] === 0x89 && bytes[1] === 0x50) return "png";
  if (bytes[0] === 0xff && bytes[1] === 0xd8) return "jpg";
  if (bytes[0] === 0x47 && bytes[1] === 0x49) return "gif";
  const head = bytes.subarray(0, 80).toString("utf8");
  if (head.includes("<svg")) return "svg";
  return null;
}

function descendant(node, name) {
  if (!node) return null;
  let found = null;
  walk(node, (child) => {
    if (!found && child.name === name) found = child;
  });
  return found;
}

function walk(node, visit) {
  for (const child of node.children || []) {
    if (typeof child === "string") continue;
    visit(child);
    walk(child, visit);
  }
}

function integer(value) {
  if (value == null || value === "") return null;
  const parsed = Number(value);
  return Number.isFinite(parsed) ? parsed : null;
}
