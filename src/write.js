import { mkdir, writeFile } from "node:fs/promises";
import path from "node:path";
import JSZip from "jszip";
import PptxGenJS from "pptxgenjs";
import { baselineOffset, measureWidth } from "./fonts.js";
import { trackingHundredths } from "./geometry.js";
import { installOfficeLayouts } from "./layouts.js";

// With exact line spacing, PowerPoint for Mac puts the baseline this fraction of
// the font size above the bottom of the line box (anchor top, insets 0).
const LINE_BELOW_BASELINE = 0.4145;

const NUMBERING = {
  decimal: "arabicPeriod",
  "decimal-leading-zero": "arabicPeriod",
  "lower-alpha": "alphaLcPeriod",
  "lower-latin": "alphaLcPeriod",
  "upper-alpha": "alphaUcPeriod",
  "upper-latin": "alphaUcPeriod",
  "lower-roman": "romanLcPeriod",
  "upper-roman": "romanUcPeriod",
};

const BULLETS = {
  disc: "2022",
  circle: "25CB",
  square: "25A0",
};

const inches = (points) => points / 72;

export async function writePptx(content, filePath, { sans = "Arial", mono = "Consolas" } = {}) {
  const pres = new PptxGenJS();
  pres.defineLayout({ name: "MARP", width: inches(content.width), height: inches(content.height) });
  pres.layout = "MARP";

  const families = new Map();
  const marginLists = [];
  let missingMetrics = false;
  for (const slideContent of content.slides) {
    const slide = pres.addSlide();
    slide.background = { color: hexRgb(slideContent.background) };
    for (const picture of slideContent.pictures) {
      if (picture.behind) addPicture(slide, picture);
    }
    for (const vector of slideContent.vectors) addVector(slide, vector);
    for (const picture of slideContent.pictures) {
      if (!picture.behind) addPicture(slide, picture);
    }
    const laidOut = expandBreaks(slideContent, sans, mono);
    for (const line of laidOut.lines) {
      missingMetrics = addLine(slide, line, sans, mono, families) || missingMetrics;
    }
    const flow = slideFlow(laidOut);
    if (flow.title) {
      missingMetrics = addBlock(slide, flow.title, sans, mono, families, "Slide Title") || missingMetrics;
    }
    const body = addBody(slide, flow.units, sans, mono, families);
    missingMetrics = body.missing || missingMetrics;
    marginLists.push(body.margins);
    const notes = slideContent.notes?.trim();
    if (notes) slide.addNotes(notes);
  }

  const warnings = [];
  for (const key of [...families.keys()].sort()) {
    const [family, target] = key.split("\0");
    if (!family || family === target) continue;
    warnings.push(`Substituted ${family} with ${target}.`);
  }
  if (missingMetrics) {
    warnings.push(
      `Could not measure ${sans} or ${mono} on this machine, so a few lines may be slightly narrower or wider.`,
    );
  }

  const raw = await pres.write({ outputType: "nodebuffer" });
  const patched = await patchSlides(raw, marginLists);
  await mkdir(path.dirname(path.resolve(filePath)), { recursive: true });
  await writeFile(filePath, patched);
  return warnings;
}

function addVector(slide, vector) {
  const [x0, y0, x1, y1] = vector.box;
  const width = Math.max(0.2, x1 - x0);
  const height = Math.max(0.2, y1 - y0);
  const shape = { rect: "rect", roundrect: "roundRect", ellipse: "ellipse" }[vector.kind] || "rect";
  const options = { x: inches(x0), y: inches(y0), w: inches(width), h: inches(height) };
  if (vector.fill) {
    options.fill = { color: hexRgb(vector.fill) };
    if (vector.opacity < 0.999) options.fill.transparency = Math.round((1 - vector.opacity) * 100);
  }
  if (vector.stroke) {
    options.line = { color: hexRgb(vector.stroke), width: Math.max(vector.strokeWidth, 0.25) };
  }
  if (vector.kind === "roundrect") {
    const short = Math.min(width, height);
    options.rectRadius = inches(Math.max(0, Math.min(vector.radius, short * 0.5)));
  }
  slide.addShape(shape, options);
}

function addPicture(slide, picture) {
  const [left, top, right, bottom] = picture.crop;
  const options = {
    data: picture.data,
    x: inches(picture.x),
    y: inches(picture.y),
    w: inches(picture.w),
    h: inches(picture.h),
  };
  const remainX = 1 - left - right;
  const remainY = 1 - top - bottom;
  if (Math.max(left, top, right, bottom) > 0.001 && remainX > 0.02 && remainY > 0.02) {
    const fullW = picture.w / remainX;
    const fullH = picture.h / remainY;
    options.w = inches(fullW);
    options.h = inches(fullH);
    options.sizing = {
      type: "crop",
      x: inches(left * fullW),
      y: inches(top * fullH),
      w: inches(picture.w),
      h: inches(picture.h),
    };
  }
  slide.addImage(options);
}

function addLine(slide, line, sans, mono, families) {
  let missing = false;
  for (const run of line.runs) {
    if (!run.text.trim()) continue;
    const target = fontFor(run, sans, mono);
    remember(families, run.family, target);
    const tracked = trackingFor(run, target);
    missing = missing || !tracked.measured;
    const offset = baselineOffset(target, run.size);
    const width = Math.max(8, run.x1 - run.x0 + run.size * 0.35);
    const height = Math.max(run.size, offset + run.size * 0.35);
    slide.addText(run.text, {
      ...box(run.x0, line.baseline - offset, width, height),
      ...runOptions(run, target, tracked.spacing, line.link),
    });
  }
  return missing;
}

function addList(slide, textList, sans, mono, families, objectName) {
  const items = textList.items.filter((item) => item.lines.length && item.lines[0].runs.length);
  if (!items.length) return false;
  let missing = false;
  const size = items[0].lines[0].runs[0].size;
  const spacing = listSpacing(items, size);
  const boxLeft = Math.min(...items.map((item) => Math.min(item.markerX, item.contentX)));
  const right = Math.max(...items.flatMap((item) => item.lines.flatMap((line) => line.runs.map((run) => run.x1))));
  const top = items[0].lines[0].baseline - (spacing - LINE_BELOW_BASELINE * size);
  const lastItem = items.at(-1);
  const last = lastItem.lines.at(-1);
  const lastText = [...lastItem.lines].reverse().find((line) => line.runs.length);
  const bottom = last.baseline + LINE_BELOW_BASELINE * lastText.runs[0].size + 4;
  const width = Math.max(right - boxLeft + size * 0.45, size);
  const height = Math.max(bottom - top, size);
  const parts = [];
  let previousBaseline = null;
  items.forEach((item, itemIndex) => {
    const before = previousBaseline == null ? 0 : item.lines[0].baseline - previousBaseline - spacing;
    item.lines.forEach((line, lineIndex) => {
      if (!line.runs.length) {
        if (lineIndex > 0) parts.push({ text: "", options: { softBreakBefore: true, lineSpacing: spacing } });
        return;
      }
      line.runs.forEach((run, runIndex) => {
        const target = fontFor(run, sans, mono);
        remember(families, run.family, target);
        const tracked = trackingFor(run, target);
        missing = missing || !tracked.measured;
        const options = runOptions(run, target, tracked.spacing, null);
        if (lineIndex === 0 && runIndex === 0) {
          options.bullet = bulletOptions(textList, item.contentX - boxLeft, itemIndex + 1);
          options.lineSpacing = spacing;
          if (before > 0) options.paraSpaceBefore = before;
        } else if (runIndex === 0) {
          options.softBreakBefore = true;
          options.lineSpacing = spacing;
        }
        parts.push({ text: run.text, options });
      });
    });
    previousBaseline = item.lines.at(-1).baseline;
  });
  const frame = box(boxLeft, top, width, height);
  if (objectName) frame.objectName = objectName;
  slide.addText(parts, frame);
  return missing;
}

function addBlock(slide, block, sans, mono, families, objectName) {
  const lines = (block.lines || []).filter((line) => line.runs);
  const filled = lines.filter((line) => line.runs.length);
  if (!filled.length) return false;
  let missing = false;
  const anchor = filled[0].runs.reduce((best, run) => (run.size > best.size ? run : best));
  const fontName = fontFor(anchor, sans, mono);
  let left = Math.min(...filled.flatMap((line) => line.runs.map((run) => run.x0)));
  let widest = 0;
  for (const line of filled) {
    let measuredWidth = 0;
    for (const run of line.runs) {
      const target = fontFor(run, sans, mono);
      remember(families, run.family, target);
      const measured = measureWidth(run.text, target, run.size, run.bold, run.italic);
      if (measured == null) {
        missing = true;
        measuredWidth += Math.max(0, run.x1 - run.x0);
      } else {
        measuredWidth += measured;
      }
    }
    widest = Math.max(widest, measuredWidth);
  }
  const chrome = Math.max(...filled.flatMap((line) => line.runs.map((run) => run.x1))) - left;
  let width = Math.max(chrome, widest) + anchor.size * 0.45;
  if (block.align && block.frame) {
    const right = Math.max(left + width, block.frame.x + block.frame.w);
    left = Math.min(left, block.frame.x);
    width = right - left;
  }
  let top;
  let height;
  let spacing = null;
  if (lines.length === 1) {
    top = lines[0].baseline - baselineOffset(fontName, anchor.size);
    height = Math.max(anchor.size, baselineOffset(fontName, anchor.size) + anchor.size * 0.4);
  } else {
    const gaps = lines.slice(0, -1).map((line, index) => lines[index + 1].baseline - line.baseline);
    spacing = Math.max(Math.min(...gaps), anchor.size);
    top = lines[0].baseline - (spacing - LINE_BELOW_BASELINE * anchor.size);
    const lastRun = filled.at(-1).runs.reduce((best, run) => (run.size > best.size ? run : best));
    height = lines.at(-1).baseline - top + lastRun.size * 0.5;
  }
  const parts = [];
  lines.forEach((line, lineIndex) => {
    if (!line.runs.length) {
      if (lineIndex > 0 && spacing != null) {
        const options = { softBreakBefore: true, lineSpacing: spacing };
        if (block.align) options.align = block.align;
        parts.push({ text: "", options });
      }
      return;
    }
    line.runs.forEach((run, runIndex) => {
      const options = runOptions(run, fontFor(run, sans, mono), 0, null);
      if (block.align) options.align = block.align;
      if (spacing != null) options.lineSpacing = spacing;
      if (lineIndex > 0 && runIndex === 0) options.softBreakBefore = true;
      parts.push({ text: run.text, options });
    });
  });
  const frame = box(left, top, width, height);
  if (objectName) frame.objectName = objectName;
  slide.addText(parts, frame);
  return missing;
}

function expandBreaks(slideContent, sans, mono) {
  return {
    ...slideContent,
    blocks: (slideContent.blocks || []).map((block) => (
      block.kind === "pre" ? block : { ...block, lines: expandLines(block.lines, sans, mono) }
    )),
    lists: (slideContent.lists || []).map((list) => expandList(list, sans, mono)),
  };
}

function expandList(list, sans, mono) {
  let extra = 0;
  const items = (list.items || []).map((item) => {
    const shifted = (item.lines || []).map((line) => ({ ...line, baseline: Number(line.baseline) + extra }));
    const lines = expandLines(shifted, sans, mono);
    const grown = (lines.at(-1)?.baseline ?? 0) - (shifted.at(-1)?.baseline ?? 0);
    extra += Math.max(0, grown);
    return { ...item, lines };
  });
  return { ...list, items };
}

// A literal <br> tag is text when Markdown HTML is off. Turn each one into a
// line break. Two in a row leave a blank line. Code keeps the tag.
function expandLines(lines, sans, mono) {
  let extra = 0;
  const output = [];
  for (const line of lines || []) {
    const produced = splitLine(line, sans, mono);
    const step = lineSize(line) * 1.15;
    produced.forEach((runs, index) => {
      output.push({ baseline: Number(line.baseline) + extra + index * step, runs });
    });
    extra += Math.max(0, produced.length - 1) * step;
  }
  while (output.length && !output[0].runs.length) output.shift();
  return output;
}

function splitLine(line, sans, mono) {
  const runs = line.runs || [];
  const left = runs.length ? Math.min(...runs.map((run) => Number(run.x0))) : 0;
  const produced = [];
  let current = [];
  const flush = () => {
    produced.push(current);
    current = [];
  };
  for (const run of runs) {
    const parts = run.mono ? null : breakParts(run.text);
    if (!parts) {
      current.push(run);
      continue;
    }
    parts.forEach((part, index) => {
      if (index > 0) flush();
      if (!part) return;
      const x0 = index === 0 ? run.x0 : left;
      current.push({ ...run, text: part, x0, x1: x0 + pieceWidth(run, part, sans, mono) });
    });
  }
  flush();
  return produced.length ? produced : [[]];
}

function breakParts(text) {
  const parts = String(text).split(/<br\b[^>]*>/gi);
  return parts.length > 1 ? parts : null;
}

function pieceWidth(run, text, sans, mono) {
  const measured = measureWidth(text, run.mono ? mono : sans, run.size, run.bold, run.italic);
  if (measured != null) return Math.max(measured, 1);
  const fraction = text.length / Math.max(String(run.text).length, 1);
  return Math.max((run.x1 - run.x0) * fraction, 1);
}

function lineSize(line) {
  const size = (line.runs || []).reduce((max, run) => Math.max(max, Number(run.size) || 0), 0);
  return size || 16;
}

function lastTextLine(lines) {
  for (let index = lines.length - 1; index >= 0; index -= 1) {
    if (lines[index].runs.length) return lines[index];
  }
  return lines[0];
}

function slideFlow(slideContent) {
  const blocks = (slideContent.blocks || []).filter((block) => block.lines?.length);
  const lists = (slideContent.lists || []).filter((list) => list.items?.length);
  const title = pickTitle(blocks);
  const units = [];
  for (const block of blocks) {
    if (block === title) continue;
    units.push({ type: "block", baseline: block.lines[0].baseline, block });
  }
  for (const list of lists) {
    list.items.forEach((item, itemIndex) => {
      if (!item.lines?.length || !item.lines[0].runs?.length) return;
      units.push({ type: "item", baseline: item.lines[0].baseline, list, item, itemIndex });
    });
  }
  units.sort((a, b) => a.baseline - b.baseline);
  return { title, units };
}

function pickTitle(blocks) {
  const headings = blocks.filter((block) => /^h[1-6]$/.test(block.kind || ""));
  if (!headings.length) return null;
  const level = Math.min(...headings.map((block) => Number(block.kind[1])));
  const top = headings.filter((block) => Number(block.kind[1]) === level);
  return top.length === 1 ? top[0] : null;
}

function addBody(slide, units, sans, mono, families) {
  if (!units.length) return { missing: false, margins: null };
  const blocks = units.filter((unit) => unit.type === "block");
  const lists = new Set(units.filter((unit) => unit.type === "item").map((unit) => unit.list));
  if (!blocks.length && lists.size === 1) {
    return { missing: addList(slide, units.find((unit) => unit.list).list, sans, mono, families, "Slide Body"), margins: null };
  }
  if (units.length === 1 && units[0].type === "block") {
    return { missing: addBlock(slide, units[0].block, sans, mono, families, "Slide Body"), margins: null };
  }
  return addFlow(slide, units, sans, mono, families);
}

function addFlow(slide, units, sans, mono, families) {
  const paragraphs = units.map((unit) => {
    if (unit.type === "block") {
      const lines = (unit.block.lines || []).filter((line) => line.runs);
      const filled = lines.filter((line) => line.runs.length);
      if (!filled.length) return null;
      const left = Math.min(...filled.flatMap((line) => line.runs.map((run) => run.x0)));
      return {
        lines,
        left,
        markerX: left,
        track: false,
        bulletSource: null,
        align: unit.block.align || null,
        frame: unit.block.frame || null,
      };
    }
    const lines = (unit.item.lines || []).filter((line) => line.runs);
    if (!lines.some((line) => line.runs.length)) return null;
    return {
      lines,
      left: unit.item.contentX,
      markerX: Math.min(unit.item.markerX, unit.item.contentX),
      track: true,
      bulletSource: unit,
      align: null,
      frame: null,
    };
  }).filter((para) => para && para.lines.some((line) => line.runs.length));
  if (!paragraphs.length) return { missing: false, margins: null };

  let missing = false;
  let boxLeft = Infinity;
  let boxRight = 0;
  for (const para of paragraphs) {
    boxLeft = Math.min(boxLeft, para.left, para.markerX);
    const measured = contentRight(para.lines, sans, mono, families, para.track);
    missing = missing || measured.missing;
    boxRight = Math.max(boxRight, measured.right);
    if (para.frame) {
      boxLeft = Math.min(boxLeft, para.frame.x);
      boxRight = Math.max(boxRight, para.frame.x + para.frame.w);
    }
  }
  const maxSize = Math.max(...paragraphs.flatMap((para) => para.lines.flatMap((line) => line.runs.map((run) => run.size))));

  let previousBaseline = null;
  let previousSize = null;
  for (const para of paragraphs) {
    const anchor = dominant(para.lines[0].runs);
    para.size = anchor.size;
    para.spacing = lineSpacingFor(para.lines, anchor.size);
    if (previousBaseline == null) {
      para.spaceBefore = 0;
    } else {
      // The next baseline is previous + line spacing + space before, plus the
      // change in how far each font sits above the bottom of its line box.
      const gap = para.lines[0].baseline - previousBaseline;
      const adjust = LINE_BELOW_BASELINE * (previousSize - anchor.size);
      let spacing = para.spacing;
      let before = gap - spacing - adjust;
      if (before < 0) {
        const floor = para.lines.length === 1 ? anchor.size : spacing;
        const fit = gap - adjust;
        spacing = Math.max(floor, Math.min(spacing, fit));
        before = gap - spacing - adjust;
        if (before < 0) before = 0;
      }
      para.spacing = spacing;
      para.spaceBefore = before;
    }
    const last = dominant(lastTextLine(para.lines).runs);
    previousBaseline = para.lines.at(-1).baseline;
    previousSize = last.size;
  }

  const first = paragraphs[0];
  const firstAnchor = dominant(first.lines[0].runs);
  const top = first.lines[0].baseline - (first.spacing - LINE_BELOW_BASELINE * firstAnchor.size);
  const lastLine = paragraphs.at(-1).lines.at(-1);
  const lastAnchor = dominant(lastTextLine(paragraphs.at(-1).lines).runs);
  const bottom = lastLine.baseline + LINE_BELOW_BASELINE * lastAnchor.size + 4;
  const width = Math.max(boxRight - boxLeft + maxSize * 0.45, maxSize);
  const height = Math.max(bottom - top, maxSize);

  const margins = [];
  const parts = [];
  paragraphs.forEach((para, paraIndex) => {
    margins.push({
      marL: para.align ? 0 : Math.max(0, Math.round((para.left - boxLeft) * 12700)),
      indent: para.bulletSource ? Math.round((para.markerX - para.left) * 12700) : 0,
    });
    const nextIsBullet = Boolean(paragraphs[paraIndex + 1]?.bulletSource);
    para.lines.forEach((line, lineIndex) => {
      if (!line.runs.length) {
        if (lineIndex === 0) return;
        const options = { softBreakBefore: true, lineSpacing: para.spacing };
        if (para.align) options.align = para.align;
        if (para.spaceBefore > 0.05) options.paraSpaceBefore = para.spaceBefore;
        if (lineIndex === para.lines.length - 1 && paraIndex < paragraphs.length - 1 && !nextIsBullet) options.breakLine = true;
        parts.push({ text: "", options });
        return;
      }
      line.runs.forEach((run, runIndex) => {
        const target = fontFor(run, sans, mono);
        remember(families, run.family, target);
        const tracked = para.track ? trackingFor(run, target) : { spacing: 0, measured: true };
        if (para.track) missing = missing || !tracked.measured;
        const options = runOptions(run, target, para.track ? tracked.spacing : 0, null);
        if (para.align) options.align = para.align;
        if (lineIndex === 0 && runIndex === 0 && para.bulletSource) {
          const { list, item, itemIndex } = para.bulletSource;
          options.bullet = bulletOptions(list, Math.max(item.contentX - boxLeft, 0), itemIndex + 1);
        }
        options.lineSpacing = para.spacing;
        if (para.spaceBefore > 0.05) options.paraSpaceBefore = para.spaceBefore;
        if (lineIndex > 0 && runIndex === 0) options.softBreakBefore = true;
        const lastRun = lineIndex === para.lines.length - 1 && runIndex === line.runs.length - 1;
        const endBeforeText = lastRun && paraIndex < paragraphs.length - 1 && !nextIsBullet;
        // A bullet run cannot also carry breakLine: the writer clears the break.
        if (endBeforeText && options.bullet) {
          parts.push({ text: run.text, options });
          parts.push({ text: "", options: { breakLine: true, lineSpacing: para.spacing } });
          return;
        }
        if (endBeforeText) options.breakLine = true;
        parts.push({ text: run.text, options });
      });
    });
  });

  const frame = box(boxLeft, top, width, height);
  frame.objectName = "Slide Body";
  slide.addText(parts, frame);
  return { missing, margins };
}

function contentRight(lines, sans, mono, families, track) {
  let right = 0;
  let missing = false;
  for (const line of lines) {
    if (!line.runs.length) continue;
    let measured = 0;
    const left = Math.min(...line.runs.map((run) => run.x0));
    for (const run of line.runs) {
      const target = fontFor(run, sans, mono);
      remember(families, run.family, target);
      const width = measureWidth(run.text, target, run.size, run.bold, run.italic);
      if (width == null) {
        missing = true;
        measured += Math.max(0, run.x1 - run.x0);
      } else {
        measured += width;
      }
      right = Math.max(right, run.x1);
    }
    if (!track) right = Math.max(right, left + measured);
  }
  return { right, missing };
}

function lineSpacingFor(lines, size) {
  if (lines.length < 2) return size * 1.65;
  let step = Infinity;
  for (let index = 1; index < lines.length; index += 1) {
    step = Math.min(step, lines[index].baseline - lines[index - 1].baseline);
  }
  return Math.max(step, size);
}

function dominant(runs) {
  return runs.reduce((best, run) => (run.size > best.size ? run : best));
}

function listSpacing(items, size) {
  const steps = [];
  let previous = null;
  for (const item of items) {
    for (const line of item.lines) {
      if (previous != null) steps.push(line.baseline - previous);
      previous = line.baseline;
    }
  }
  if (!steps.length) return size * 1.65;
  return Math.max(Math.min(...steps), size);
}

function bulletOptions(textList, margin, startAt) {
  const numbering = NUMBERING[textList.marker];
  const indent = margin > 0 ? margin : 0.5;
  if (numbering) return { type: "number", style: numbering, indent, startAt };
  return { characterCode: BULLETS[textList.marker] || literalBullet(textList.marker), indent };
}

function literalBullet(marker) {
  const literal = String(marker).replace(/^["']|["']$/g, "");
  const chars = [...literal];
  if (chars.length >= 1 && chars.length <= 2) {
    const hex = chars[0].codePointAt(0).toString(16).toUpperCase();
    if (hex.length === 4) return hex;
  }
  return "2022";
}

function box(x, y, w, h) {
  return {
    x: inches(x),
    y: inches(y),
    w: inches(w),
    h: inches(h),
    margin: 0,
    valign: "top",
    wrap: false,
  };
}

function runOptions(run, fontName, spacing, link) {
  const options = {
    fontFace: fontName,
    fontSize: run.size,
    color: hexRgb(run.color),
  };
  if (run.bold) options.bold = true;
  if (run.italic) options.italic = true;
  if (spacing) options.charSpacing = spacing / 100;
  if (run.highlight) options.highlight = hexRgb(run.highlight);
  const href = run.link || link;
  if (href) options.hyperlink = { url: href };
  return options;
}

function trackingFor(run, fontName) {
  const measured = measureWidth(run.text, fontName, run.size, run.bold, run.italic);
  if (measured == null) return { spacing: 0, measured: false };
  return {
    spacing: trackingHundredths(run.text, measured, Math.max(0, run.x1 - run.x0)),
    measured: true,
  };
}

function fontFor(run, sans, mono) {
  return run.mono ? mono : sans;
}

function remember(families, family, target) {
  families.set(`${family}\0${target}`, true);
}

function hexRgb(rgb) {
  return rgb.map((part) => Math.max(0, Math.min(255, Math.round(part))).toString(16).padStart(2, "0")).join("").toUpperCase();
}

async function patchSlides(raw, marginLists) {
  const zip = await JSZip.loadAsync(raw);
  const names = Object.keys(zip.files).filter((name) => /^ppt\/slides\/slide\d+\.xml$/.test(name));
  await Promise.all(
    names.map(async (name) => {
      const index = Number(name.match(/slide(\d+)\.xml/)[1]) - 1;
      const original = await zip.file(name).async("string");
      let xml = original
        .replace(/<a:ln\s*\/>/g, "<a:ln><a:noFill/></a:ln>")
        .replace(/<a:ln>\s*<\/a:ln>/g, "<a:ln><a:noFill/></a:ln>");
      xml = markShape(xml, "Slide Title", "title");
      xml = markShape(xml, "Slide Body", "body");
      xml = lockAutofit(xml, "Slide Title");
      xml = lockAutofit(xml, "Slide Body");
      xml = patchBodyMargins(xml, marginLists[index]);
      if (xml !== original) zip.file(name, xml);
    }),
  );
  await installOfficeLayouts(zip);
  return zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
}

function markShape(xml, name, ph) {
  const at = xml.indexOf(`name="${name}"`);
  if (at < 0) return xml;
  const spEnd = xml.indexOf("</p:nvSpPr>", at);
  if (spEnd < 0) return xml;
  const placeholder = `<p:nvPr><p:ph type="${ph}"${ph === "body" ? ' idx="1"' : ""}/></p:nvPr>`;
  const empty = xml.indexOf("<p:nvPr/>", at);
  const open = xml.indexOf("<p:nvPr>", at);
  if (empty >= 0 && empty < spEnd) return xml.slice(0, empty) + placeholder + xml.slice(empty + "<p:nvPr/>".length);
  const close = open >= 0 ? xml.indexOf("</p:nvPr>", open) : -1;
  if (open >= 0 && close > open && close < spEnd && !xml.slice(open, close).includes("<p:ph")) {
    return xml.slice(0, open) + placeholder + xml.slice(close + "</p:nvPr>".length);
  }
  return xml;
}

// The master title and body use autofit. Leaving it on lets a layout change
// shrink the measured type, down to a few points, to fit the new box.
function lockAutofit(xml, name) {
  const at = xml.indexOf(`name="${name}"`);
  if (at < 0) return xml;
  const end = xml.indexOf("</p:sp>", at);
  if (end < 0) return xml;
  const shape = xml.slice(at, end).replace(/<a:normAutofit\s*\/>/g, "");
  if (shape.includes("<a:noAutofit")) return xml.slice(0, at) + shape + xml.slice(end);
  const locked = shape
    .replace(/<a:bodyPr\b([^>]*?)\/>/, "<a:bodyPr$1><a:noAutofit/></a:bodyPr>")
    .replace(/<a:bodyPr\b([^>]*)>\s*<\/a:bodyPr>/, "<a:bodyPr$1><a:noAutofit/></a:bodyPr>");
  return xml.slice(0, at) + locked + xml.slice(end);
}

function patchBodyMargins(xml, margins) {
  if (!margins?.length) return xml;
  const at = xml.indexOf('name="Slide Body"');
  if (at < 0) return xml;
  const txStart = xml.indexOf("<p:txBody>", at);
  const txEnd = txStart >= 0 ? xml.indexOf("</p:txBody>", txStart) : -1;
  if (txStart < 0 || txEnd < 0) return xml;
  let index = 0;
  const body = xml.slice(txStart, txEnd).replace(/<a:p>[\s\S]*?<\/a:p>/g, (para) => {
    const margin = margins[index];
    index += 1;
    if (!margin) return para;
    return para.replace(/<a:pPr\b([^>]*)>/g, (tag, attrs) => {
      const cleaned = attrs.replace(/\s(?:marL|indent)="[^"]*"/g, "");
      return `<a:pPr${cleaned} marL="${margin.marL}" indent="${margin.indent}">`;
    });
  });
  return xml.slice(0, txStart) + body + xml.slice(txEnd);
}
