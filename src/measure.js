// Measure a Marp deck the way the PDF export does: Marp Core renders HTML
// and CSS, Chrome lays it out, and we read the boxes instead of printing.
import { Marp } from "@marp-team/marp-core";
import puppeteer from "puppeteer-core";
import { extendClassRules, markdownUsesClass } from "./classes.js";
import { escapeUnknownTags } from "./tags.js";
import { registerThemes } from "./themes.js";
import { mkdtempSync, readFileSync, rmSync, writeFileSync, existsSync } from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";
import { pathToFileURL } from "node:url";

const PX_TO_PT = 72 / 96;
const CHROME = [
  process.env.CHROME_PATH,
  "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
  "/Applications/Chromium.app/Contents/MacOS/Chromium",
  "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
  "/usr/bin/google-chrome",
  "/usr/bin/google-chrome-stable",
  "/usr/bin/chromium",
  "/usr/bin/chromium-browser",
].filter(Boolean);

export async function measureMarkdown(mdPath, { html: allowHtml = false, themeSet = [] } = {}) {
  if (!mdPath) throw new Error("md2pptx: pass a Markdown file.");

  const executablePath = CHROME.find((candidate) => existsSync(candidate));
  if (!executablePath) {
    throw new Error("md2pptx: Chrome is required to place the slides. Set CHROME_PATH to the browser binary.");
  }

  const markdown = readFileSync(mdPath, "utf8").replace(/^\uFEFF/, "");
  const useHtml = allowHtml || markdownUsesClass(markdown);
  const marp = new Marp({
    html: useHtml,
    inlineSVG: true,
    container: [],
    slideContainer: [],
    minifyCSS: false,
  });
  const directory = path.dirname(path.resolve(mdPath));
  const themeWarnings = registerThemes(marp, markdown, directory, themeSet);
  const { html, css, comments } = marp.render(useHtml ? escapeUnknownTags(markdown) : markdown);
  const styled = extendClassRules(css);
  const work = mkdtempSync(path.join(tmpdir(), "md2pptx-"));
  const htmlPath = path.join(work, "deck.html");
  const base = pathToFileURL(directory.endsWith(path.sep) ? directory : directory + path.sep).href;
  writeFileSync(
    htmlPath,
    `<!DOCTYPE html><html><head><meta charset="utf-8"><base href="${base}"><style>${styled}</style></head><body>${html}</body></html>`,
  );

let browser;
try {
  browser = await puppeteer.launch({
    executablePath,
    headless: true,
    args: ["--allow-file-access-from-files", "--disable-gpu", "--hide-scrollbars"],
  });
  const page = await browser.newPage();
  await page.goto(pathToFileURL(htmlPath).href, { waitUntil: "networkidle0", timeout: 60000 });
  const layout = await page.evaluate(() => {
    const section = document.querySelector("section");
    if (!section) return null;
    return { width: section.offsetWidth, height: section.offsetHeight };
  });
  if (!layout || layout.width < 2 || layout.height < 2) {
    throw new Error("md2pptx: Marp did not render any slides.");
  }
  await page.setViewport({ width: Math.ceil(layout.width), height: Math.ceil(layout.height), deviceScaleFactor: 1 });
  await page.emulateMediaType("print");
  await page.evaluate(async () => {
    await document.fonts.ready;
    await new Promise((resolve) => requestAnimationFrame(() => requestAnimationFrame(() => resolve())));
  });

  const measured = await page.evaluate(async () => {
    const warnings = [];
    const slides = [];
    let rasterSerial = 0;

    const svgs = [...document.querySelectorAll("svg[data-marpit-svg]")];
    for (const svg of svgs) {
      const section = contentSection(svg);
      if (!section) continue;
      // The svg is the slide. A split background keeps the text section in a
      // narrower foreignObject, so positions are taken from the svg, not that section.
      const origin = svg.getBoundingClientRect();
      const viewBox = svg.viewBox && svg.viewBox.baseVal;
      const slidePx = viewBox && viewBox.width ? viewBox.width : section.offsetWidth;
      const scale = origin.width > 0 ? slidePx / origin.width : 1;
      const toPt = (px) => px * scale * (72 / 96);
      const boxOf = (rect) => ({
        x: toPt(rect.left - origin.left),
        y: toPt(rect.top - origin.top),
        w: toPt(rect.width),
        h: toPt(rect.height),
      });
      const localY = (clientY) => toPt(clientY - origin.top);

      const background = slideBackground(svg, section);
      const shapes = [];
      const images = [];
      const runs = [];
      const rasters = [];
      const lineInfo = new WeakMap();
      const listIds = new WeakMap();
      const listEls = [];
      const blockIds = { ids: new WeakMap(), kinds: [], align: [], frame: [], next: 0 };
      markAlignedBlocks(section);

      for (const el of section.querySelectorAll("mjx-container, .katex")) {
        el.dataset.raster = String(rasterSerial);
        rasterSerial += 1;
        const rect = el.getBoundingClientRect();
        if (rect.width < 1 || rect.height < 1) continue;
        rasters.push({ id: el.dataset.raster, ...boxOf(rect) });
      }

      for (const el of walk(svg)) {
        if (el.closest("[data-raster]")) continue;
        if (el === section) continue;
        const style = getComputedStyle(el);
        if (style.display === "none" || style.visibility === "hidden") continue;
        const rect = el.getBoundingClientRect();
        if (rect.width < 0.4 || rect.height < 0.4) continue;
        if (rect.right < origin.left + 0.5 || rect.bottom < origin.top + 0.5) continue;
        if (rect.left > origin.right - 0.5 || rect.top > origin.bottom - 0.5) continue;

        const imageUrl = firstUrl(style.backgroundImage);
        if (imageUrl && el.tagName !== "SECTION") {
          const placed = await placeImage(boxOf(rect), imageUrl, style.backgroundSize, style.backgroundPosition);
          if (placed) images.push({ ...placed, behind: true });
          else warnings.push(`Could not read background image ${imageUrl}`);
        }

        if (el.tagName === "IMG" && el.src) {
          const fit = style.objectFit || "fill";
          const placed = await placeImage(boxOf(rect), el.src, fit === "fill" ? "100% 100%" : fit, style.objectPosition || "50% 50%");
          if (placed) images.push({ ...placed, behind: false });
          else warnings.push(`Could not read image ${el.src}`);
        }

        // Inline code and syntax tokens are formatting inside a text box, not shapes.
        const codeHost = el.closest("pre, marp-pre");
        const inlineChip = el.matches("code, kbd, samp") && !codeHost;
        const insideCode = codeHost && codeHost !== el;
        const shape = inlineChip || insideCode ? null : shapeOf(el, style, boxOf(rect));
        const slideW = toPt(slidePx);
        const slideH = toPt(viewBox && viewBox.height ? viewBox.height : section.offsetHeight);
        const coversSlide = shape && shape.x <= 1 && shape.y <= 1 && shape.w >= slideW - 2 && shape.h >= slideH - 2;
        if (shape && !coversSlide) shapes.push(shape);
      }

      for (const node of textNodes(section)) {
        if (node.parentElement && node.parentElement.closest("[data-raster]")) continue;
        measureText(node, { runs, lineInfo, boxOf, localY, scale, listIds, listEls, blockIds });
      }

      for (const li of section.querySelectorAll("li")) {
        if (li.parentElement && listIds.has(li.parentElement)) continue;
        const marker = markerShape(li, lineInfo, origin, scale);
        if (marker) {
          if (marker.shape) shapes.push(marker.shape);
          if (marker.run) runs.push(marker.run);
        }
      }

      const grouped = groupLists(listEls, runs, lineInfo, origin, scale);
      const blocked = groupBlocks(runs, blockIds);
      const keptRuns = runs.filter((run) => !grouped.drop.has(run) && !blocked.drop.has(run));
      runs.length = 0;
      runs.push(...keptRuns);

      for (const host of svg.querySelectorAll("section")) {
        for (const which of ["::before", "::after"]) {
          const run = pseudoRun(host, which, origin, scale);
          if (run) runs.push(run);
        }
      }

      slides.push({
        background: background.alpha > 0.99 ? background.rgb : [255, 255, 255],
        notes: "",
        shapes,
        images,
        runs,
        lists: grouped.lists,
        blocks: blocked.blocks,
        rasters,
      });
      if (background.alpha <= 0.99 && background.alpha > 0.01) {
        shapes.unshift({
          kind: "rect",
          x: 0,
          y: 0,
          w: toPt(slidePx),
          h: toPt(viewBox && viewBox.height ? viewBox.height : section.offsetHeight),
          fill: background.rgb,
          opacity: background.alpha,
          radius: 0,
          stroke: null,
          strokeWidth: 0,
        });
      }
    }

    return { slides, warnings };

    function slideBackground(svg, content) {
      const own = parseColor(getComputedStyle(content).backgroundColor);
      if (own && own.alpha > 0.5) return own;
      const layer = svg.querySelector('section[data-marpit-advanced-background="background"]');
      if (layer) {
        const color = parseColor(getComputedStyle(layer).backgroundColor);
        if (color && color.alpha > 0.05) return color;
      }
      return own || { rgb: [255, 255, 255], alpha: 1 };
    }

    function contentSection(svg) {
      return (
        svg.querySelector('section[data-marpit-advanced-background="content"]') ||
        svg.querySelector("section:not([data-marpit-advanced-background])") ||
        svg.querySelector("section")
      );
    }

    function walk(root) {
      const found = [];
      const visit = (el) => {
        for (const child of el.children) {
          found.push(child);
          visit(child);
        }
      };
      visit(root);
      return found;
    }

    function textNodes(root) {
      const found = [];
      const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT, {
        acceptNode(node) {
          if (!node.textContent) return NodeFilter.FILTER_REJECT;
          const parent = node.parentElement;
          if (!parent || parent.closest("script, style, noscript")) return NodeFilter.FILTER_REJECT;
          return NodeFilter.FILTER_ACCEPT;
        },
      });
      let node = walker.nextNode();
      while (node) {
        found.push(node);
        node = walker.nextNode();
      }
      return found;
    }

    function measureText(startNode, ctx) {
      let node = startNode;
      let offset = 0;
      const style = getComputedStyle(node.parentElement);
      const sizePx = parsePx(style.fontSize) * visualScale(node.parentElement);
      const family = style.fontFamily.split(",")[0].replace(/^["']|["']$/g, "");
      const color = parseColor(style.color) || { rgb: [0, 0, 0], alpha: 1 };
      const bold = Number(style.fontWeight) >= 550 || style.fontWeight === "bold";
      const italic = style.fontStyle === "italic" || style.fontStyle === "oblique";
      const mono = isMono(style.fontFamily, node.parentElement);
      const href = node.parentElement.closest("a[href]")?.href || null;

      while (node && offset < node.textContent.length) {
        const text = node.textContent;
        if (text[offset] === "\n" || text[offset] === "\r") {
          offset += 1;
          continue;
        }
        const range = document.createRange();
        range.setStart(node, offset);
        range.setEnd(node, offset + 1);
        const first = [...range.getClientRects()];
        if (!first.length) {
          offset += 1;
          continue;
        }
        const top = first[0].top;
        let end = offset + 1;
        while (end < text.length && text[end] !== "\n" && text[end] !== "\r") {
          range.setEnd(node, end + 1);
          const next = [...range.getClientRects()];
          const last = next[next.length - 1];
          if (!last || Math.abs(last.top - top) > 0.6) break;
          end += 1;
        }
        range.setStart(node, offset);
        range.setEnd(node, end);
        const rect = range.getBoundingClientRect();
        const fragment = text.slice(offset, end);
        const inPre = !!(node.parentElement && node.parentElement.closest("pre, marp-pre"));
        const keep = inPre ? fragment.length > 0 : !!fragment.trim();
        if (keep && rect.width > 0.2 && rect.height > 0.2) {
          const probed = probeBaseline(node, end);
          node = probed.node;
          const box = ctx.boxOf(rect);
          const baseline = ctx.localY(probed.y);
          const run = {
            text: fragment,
            x: box.x,
            y: box.y,
            w: Math.max(box.w, 0.5),
            h: box.h,
            baseline,
            size: sizePx * (72 / 96),
            color: color.rgb,
            bold,
            italic,
            mono,
            family,
            href: href && /^https?:|^mailto:/i.test(href) ? href : null,
            highlight: inlineHighlight(node.parentElement),
          };
          const membership = listMembership(startNode, ctx.listIds, ctx.listEls);
          if (membership) {
            run.listId = membership.listId;
            run.itemIndex = membership.itemIndex;
          } else {
            const blockId = blockMembership(startNode, ctx.blockIds, ctx.boxOf);
            if (blockId !== null) run.blockId = blockId;
          }
          ctx.runs.push(run);
          const li = startNode.parentElement && startNode.parentElement.closest("li");
          if (li && !ctx.lineInfo.has(li)) {
            ctx.lineInfo.set(li, { baseline: probed.y, contentLeft: rect.left, font: style.font });
          }
        }
        offset = end;
      }
    }

    function probeBaseline(node, offset) {
      const probe = document.createElement("span");
      probe.style.cssText = "display:inline-block;width:0;height:0;overflow:hidden;vertical-align:baseline;line-height:0;padding:0;margin:0;border:0;font-size:0";
      const range = document.createRange();
      range.setStart(node, Math.max(0, Math.min(offset, node.textContent.length)));
      range.collapse(true);
      range.insertNode(probe);
      const y = probe.getBoundingClientRect().top;
      const left = probe.previousSibling;
      const right = probe.nextSibling;
      probe.remove();
      if (left && right && left.nodeType === 3 && right.nodeType === 3) {
        left.textContent += right.textContent;
        right.remove();
        return { y, node: left };
      }
      if (right && right.nodeType === 3) return { y, node: right };
      if (left && left.nodeType === 3) return { y, node: left };
      return { y, node };
    }

    function markAlignedBlocks(section) {
      const skip = "p, h1, h2, h3, h4, h5, h6, blockquote, pre, marp-pre, li, table";
      for (const el of section.querySelectorAll("*")) {
        const tag = el.tagName.toLowerCase();
        if (tag === "section" || tag === "ul" || tag === "ol") continue;
        if (el.closest(skip)) continue;
        const style = getComputedStyle(el);
        if (style.display === "none" || style.visibility === "hidden") continue;
        const blocky = style.display === "block" || style.display === "flex" || style.display === "grid";
        if (!blocky || !el.textContent || !el.textContent.trim()) continue;
        el.dataset.md2pptxBlock = "1";
      }
    }

    function blockMembership(node, blockIds, boxOf) {
      const parent = node.parentElement;
      if (!parent || parent.closest("table")) return null;
      const pre = parent.closest("pre, marp-pre");
      let block = pre || (parent.closest("li") ? null : parent.closest("p, h1, h2, h3, h4, h5, h6, blockquote"));
      if (!block) block = parent.closest("[data-md2pptx-block]");
      if (!block) return null;
      if (!blockIds.ids.has(block)) {
        const id = blockIds.next;
        blockIds.next += 1;
        blockIds.ids.set(block, id);
        blockIds.kinds[id] = blockKind(block);
        blockIds.align[id] = paragraphAlign(getComputedStyle(block).textAlign);
        const rect = block.getBoundingClientRect();
        blockIds.frame[id] = boxOf(rect);
      }
      return blockIds.ids.get(block);
    }

    function paragraphAlign(value) {
      if (value === "center") return "center";
      if (value === "right" || value === "end") return "right";
      if (value === "justify") return "justify";
      return null;
    }

    function blockKind(block) {
      const tag = block.tagName.toLowerCase();
      if (tag === "marp-pre") return "pre";
      return tag;
    }

    function inlineHighlight(el) {
      if (!el) return null;
      const chip = el.closest("code, kbd, samp");
      if (!chip || chip.closest("pre, marp-pre")) return null;
      const bg = parseColor(getComputedStyle(chip).backgroundColor);
      if (!bg || bg.alpha <= 0.01) return null;
      const alpha = Math.min(1, bg.alpha);
      return bg.rgb.map((channel) => Math.round(channel * alpha + 255 * (1 - alpha)));
    }

    function groupBlocks(runs, blockIds) {
      const kinds = blockIds.kinds;
      const drop = new Set();
      const grouped = new Map();
      for (const run of runs) {
        if (run.blockId == null) continue;
        drop.add(run);
        if (!grouped.has(run.blockId)) grouped.set(run.blockId, []);
        grouped.get(run.blockId).push(run);
      }
      const blocks = [];
      for (const [blockId, mine] of grouped) {
        const lines = [];
        for (const run of [...mine].sort((a, b) => a.baseline - b.baseline || a.x - b.x)) {
          const line = lines.find((candidate) => Math.abs(candidate.baseline - run.baseline) < 0.8);
          if (line) line.runs.push(run);
          else lines.push({ baseline: run.baseline, runs: [run] });
        }
        for (const line of lines) line.runs.sort((a, b) => a.x - b.x);
        blocks.push({
          kind: kinds[blockId] || "p",
          align: blockIds.align[blockId] || null,
          frame: blockIds.frame[blockId] || null,
          lines: lines.map((line) => ({
            baseline: line.baseline,
            runs: line.runs.map((run) => ({
              text: run.text,
              x: run.x,
              w: run.w,
              size: run.size,
              color: run.color,
              bold: run.bold,
              italic: run.italic,
              mono: run.mono,
              family: run.family,
              href: run.href,
              highlight: run.highlight,
            })),
          })),
        });
      }
      return { blocks, drop };
    }

    function listMembership(node, listIds, listEls) {
      const parent = node.parentElement;
      if (!parent || parent.closest("pre, marp-pre, table")) return null;
      const li = parent.closest("li");
      if (!li) return null;
      const list = li.parentElement;
      if (!list || (list.tagName !== "UL" && list.tagName !== "OL")) return null;
      const type = getComputedStyle(li).listStyleType;
      if (!type || type === "none") return null;
      if (!listIds.has(list)) {
        listIds.set(list, listEls.length);
        listEls.push(list);
      }
      const items = [...list.children].filter((el) => el.tagName === "LI");
      const itemIndex = items.indexOf(li);
      if (itemIndex < 0) return null;
      return { listId: listIds.get(list), itemIndex };
    }

    function groupLists(listEls, runs, lineInfo, origin, scale) {
      const drop = new Set();
      const lists = [];
      listEls.forEach((list, id) => {
        const mine = runs.filter((run) => run.listId === id);
        if (!mine.length) return;
        mine.forEach((run) => drop.add(run));
        const sample = list.querySelector("li");
        const style = getComputedStyle(sample);
        const markerStyle = getComputedStyle(sample, "::marker");
        const color = parseColor(markerStyle.color) || parseColor(style.color) || { rgb: [0, 0, 0], alpha: 1 };
        const lis = [...list.children].filter((el) => el.tagName === "LI");
        const items = [];
        for (let itemIndex = 0; itemIndex < lis.length; itemIndex += 1) {
          const itemRuns = mine.filter((run) => run.itemIndex === itemIndex);
          if (!itemRuns.length) continue;
          const lines = [];
          for (const run of [...itemRuns].sort((a, b) => a.baseline - b.baseline || a.x - b.x)) {
            const line = lines.find((candidate) => Math.abs(candidate.baseline - run.baseline) < 0.8);
            if (line) line.runs.push(run);
            else lines.push({ baseline: run.baseline, runs: [run] });
          }
          for (const line of lines) line.runs.sort((a, b) => a.x - b.x);
          const mark = markerShape(lis[itemIndex], lineInfo, origin, scale);
          const markerX = mark && mark.shape ? mark.shape.x : mark && mark.run ? mark.run.x : lines[0].runs[0].x;
          items.push({
            markerX,
            contentX: lines[0].runs[0].x,
            lines: lines.map((line) => ({
              baseline: line.baseline,
              runs: line.runs.map((run) => ({
                text: run.text,
                x: run.x,
                w: run.w,
                size: run.size,
                color: run.color,
                bold: run.bold,
                italic: run.italic,
                mono: run.mono,
                family: run.family,
                href: run.href,
              })),
            })),
          });
        }
        if (!items.length) return;
        lists.push({
          marker: style.listStyleType || "disc",
          color: color.rgb,
          items,
        });
      });
      return { lists, drop };
    }

    function markerShape(li, lineInfo, origin, scale) {
      const style = getComputedStyle(li);
      const marker = getComputedStyle(li, "::marker");
      if (marker.display === "none" || style.listStyleType === "none") return null;
      const info = lineInfo.get(li);
      if (!info) return null;
      const toPt = (px) => px * scale * (72 / 96);
      const color = parseColor(marker.color) || { rgb: [0, 0, 0], alpha: 1 };
      const kind = style.listStyleType;
      if (kind === "disc" || kind === "circle" || kind === "square") {
        const canvas = document.createElement("canvas").getContext("2d");
        canvas.font = info.font;
        const ascent = Math.round(canvas.measureText("Hg").fontBoundingBoxAscent || parsePx(style.fontSize) * 0.8);
        // Blink's list marker: outside symbols sit (ascent*2/3 + 8px) before the
        // text, and the disc itself is drawn inside that box. See ListMarker.
        const twoThirds = Math.floor((ascent * 2) / 3);
        const bullet = Math.floor((twoThirds + 1) / 2);
        const markerLeft = info.contentLeft - (twoThirds + 7 + 1);
        const x = markerLeft + 1;
        const y = info.baseline - ascent + (3 * (ascent - twoThirds)) / 2;
        const shape = {
          kind: kind === "square" ? "rect" : "ellipse",
          x: toPt(x - origin.left),
          y: toPt(y - origin.top),
          w: toPt(bullet),
          h: toPt(bullet),
          fill: kind === "circle" ? null : color.rgb,
          opacity: color.alpha,
          radius: 0,
          stroke: kind === "circle" ? color.rgb : null,
          strokeWidth: kind === "circle" ? toPt(1) : 0,
        };
        return { shape };
      }
      const label = markerLabel(li, kind);
      if (!label) return null;
      const canvas = document.createElement("canvas").getContext("2d");
      canvas.font = marker.font || info.font;
      const width = canvas.measureText(label).width;
      const sizePx = parsePx(marker.fontSize || style.fontSize);
      return {
        run: {
          text: label,
          x: toPt(info.contentLeft - width - origin.left),
          y: toPt(info.baseline - sizePx - origin.top),
          w: toPt(Math.max(width, 1)),
          h: toPt(sizePx),
          baseline: toPt(info.baseline - origin.top),
          size: sizePx * (72 / 96),
          color: color.rgb,
          bold: Number(marker.fontWeight) >= 550,
          italic: marker.fontStyle === "italic",
          mono: isMono(marker.fontFamily || "", li),
          family: (marker.fontFamily || style.fontFamily).split(",")[0].replace(/^["']|["']$/g, ""),
          href: null,
        },
      };
    }

    function markerLabel(li, kind) {
      const items = [...li.parentElement.children].filter((el) => el.tagName === "LI");
      const number = items.indexOf(li) + 1;
      if (kind === "decimal") return `${number}.`;
      if (kind === "decimal-leading-zero") return `${number < 10 ? "0" : ""}${number}.`;
      const quoted = quotedContent(getComputedStyle(li, "::marker").content);
      return quoted;
    }

    function pseudoRun(host, which, origin, scale) {
      const style = getComputedStyle(host, which);
      const text = quotedContent(style.content);
      if (!text || style.display === "none" || style.visibility === "hidden") return null;
      if (style.position !== "absolute" && style.position !== "fixed") return null;
      const probe = document.createElement("span");
      probe.textContent = text;
      probe.style.position = "absolute";
      probe.style.margin = "0";
      probe.style.padding = style.padding;
      probe.style.left = style.left;
      probe.style.right = style.right;
      probe.style.top = style.top;
      probe.style.bottom = style.bottom;
      probe.style.font = style.font;
      probe.style.lineHeight = style.lineHeight;
      probe.style.whiteSpace = "pre";
      host.appendChild(probe);
      const rect = probe.getBoundingClientRect();
      const mark = document.createElement("span");
      mark.style.cssText = "display:inline-block;width:0;height:0;overflow:hidden;vertical-align:baseline;line-height:0;padding:0;margin:0;border:0;font-size:0";
      probe.appendChild(mark);
      const baseline = mark.getBoundingClientRect().top;
      probe.remove();
      if (rect.width < 0.2 || rect.height < 0.2) return null;
      const toPt = (px) => px * scale * (72 / 96);
      const color = parseColor(style.color) || { rgb: [0, 0, 0], alpha: 1 };
      const family = style.fontFamily.split(",")[0].replace(/^["']|["']$/g, "");
      return {
        text,
        x: toPt(rect.left - origin.left),
        y: toPt(rect.top - origin.top),
        w: toPt(rect.width),
        h: toPt(rect.height),
        baseline: toPt(baseline - origin.top),
        size: parsePx(style.fontSize) * (72 / 96),
        color: color.rgb,
        bold: Number(style.fontWeight) >= 550,
        italic: style.fontStyle === "italic",
        mono: isMono(style.fontFamily, host),
        family,
        href: null,
      };
    }

    function shapeOf(el, style, box) {
      const fill = parseColor(style.backgroundColor);
      const radius = Math.max(parsePx(style.borderTopLeftRadius), parsePx(style.borderTopRightRadius));
      const sides = ["Top", "Right", "Bottom", "Left"].map((side) => ({
        side,
        width: style[`border${side}Style`] === "none" ? 0 : parsePx(style[`border${side}Width`]),
        color: parseColor(style[`border${side}Color`]),
      }));
      const painted = sides.filter((side) => side.width >= 0.4 && side.color && side.color.alpha > 0.01);
      const hasFill = fill && fill.alpha > 0.01;
      if (!hasFill && painted.length === 0) return null;
      if (painted.length === 1 && !hasFill) {
        return borderStrip(box, painted[0], parsePx(style.borderTopLeftRadius));
      }
      const stroke = painted.length >= 2 ? painted[0] : null;
      return {
        kind: radius >= 1 ? "roundrect" : "rect",
        ...box,
        fill: hasFill ? fill.rgb : null,
        opacity: hasFill ? fill.alpha : 1,
        radius: radius * (72 / 96),
        stroke: stroke && stroke.color ? stroke.color.rgb : null,
        strokeWidth: stroke ? stroke.width * (72 / 96) : 0,
      };
    }

    function borderStrip(box, side, radiusPx) {
      const width = side.width * (72 / 96);
      let x = box.x;
      let y = box.y;
      let w = box.w;
      let h = box.h;
      if (side.side === "Left") w = width;
      else if (side.side === "Right") {
        x = box.x + box.w - width;
        w = width;
      } else if (side.side === "Top") h = width;
      else {
        y = box.y + box.h - width;
        h = width;
      }
      return {
        kind: radiusPx >= 1 ? "roundrect" : "rect",
        x,
        y,
        w,
        h,
        fill: side.color.rgb,
        opacity: side.color.alpha,
        radius: 0,
        stroke: null,
        strokeWidth: 0,
      };
    }

    async function placeImage(box, url, size, position) {
      const natural = await naturalSize(url);
      if (!natural) return null;
      const [iw, ih] = natural;
      if (iw < 1 || ih < 1) return null;
      const [px, py] = parsePosition(position);
      const drawn = drawnSize(size, box, iw, ih);
      return drawn ? clipImage(url, box, drawn.w, drawn.h, px, py) : null;
    }

    // One length, such as 100%, sets that axis and keeps the source ratio.
    // Two lengths stretch. cover and contain scale uniformly, then the drawn
    // image is clipped to the element.
    function drawnSize(size, box, iw, ih) {
      const layer = String(size || "auto").split(",")[0].trim().toLowerCase();
      if (layer === "cover") {
        const scale = Math.max(box.w / iw, box.h / ih);
        return { w: iw * scale, h: ih * scale };
      }
      if (layer === "contain" || layer === "fit") {
        const scale = Math.min(box.w / iw, box.h / ih);
        return { w: iw * scale, h: ih * scale };
      }
      const parts = layer.split(/\s+/).filter(Boolean);
      const width = cssLength(parts[0] || "auto", box.w);
      const height = cssLength(parts[1] || "auto", box.h);
      if (width == null && height == null) return { w: iw * (72 / 96), h: ih * (72 / 96) };
      if (width == null) return { w: height * (iw / ih), h: height };
      if (height == null) return { w: width, h: width * (ih / iw) };
      return { w: width, h: height };
    }

    function cssLength(token, area) {
      if (!token || token === "auto") return null;
      if (token.endsWith("%")) {
        const n = Number(token.slice(0, -1));
        return Number.isFinite(n) ? (n / 100) * area : null;
      }
      if (token.endsWith("px")) {
        const n = Number.parseFloat(token);
        return Number.isFinite(n) ? n * (72 / 96) : null;
      }
      return null;
    }

    function clipImage(url, box, dw, dh, px, py) {
      if (!(dw > 0) || !(dh > 0)) return null;
      const left = box.x + (box.w - dw) * px;
      const top = box.y + (box.h - dh) * py;
      const right = left + dw;
      const bottom = top + dh;
      const visL = Math.max(left, box.x);
      const visT = Math.max(top, box.y);
      const visR = Math.min(right, box.x + box.w);
      const visB = Math.min(bottom, box.y + box.h);
      if (visR - visL < 0.2 || visB - visT < 0.2) return null;
      return {
        src: url,
        x: visL,
        y: visT,
        w: visR - visL,
        h: visB - visT,
        crop: [
          Math.max(0, (visL - left) / dw),
          Math.max(0, (visT - top) / dh),
          Math.max(0, (right - visR) / dw),
          Math.max(0, (bottom - visB) / dh),
        ],
      };
    }

    function naturalSize(url) {
      return new Promise((resolve) => {
        const image = new Image();
        image.onload = () => resolve([image.naturalWidth, image.naturalHeight]);
        image.onerror = () => resolve(null);
        image.src = url;
      });
    }

    function parsePosition(value) {
      const parts = (value || "50% 50%").trim().split(/\s+/);
      const x = parts[0] || "50%";
      const y = parts[1] || x;
      return [axis(x), axis(y)];
    }

    function axis(token) {
      if (token === "left" || token === "top") return 0;
      if (token === "right" || token === "bottom") return 1;
      if (token === "center") return 0.5;
      if (token.endsWith("%")) return Number(token.slice(0, -1)) / 100;
      return 0.5;
    }

    function firstUrl(value) {
      if (!value || value === "none") return null;
      const match = /url\((?:"([^"]+)"|'([^']+)'|([^)]+))\)/.exec(value);
      if (!match) return null;
      return match[1] || match[2] || match[3];
    }

    function quotedContent(value) {
      if (!value || value === "none" || value === "normal") return null;
      const match = /^"([\s\S]*)"$/.exec(value) || /^'([\s\S]*)'$/.exec(value);
      if (!match) return null;
      return match[1].replace(/\\"/g, '"').replace(/\\'/g, "'");
    }

    function parseColor(value) {
      if (!value || value === "transparent") return null;
      const match = /rgba?\(\s*([\d.]+)[,\s]+([\d.]+)[,\s]+([\d.]+)(?:[,\s/]+([\d.]+))?\s*\)/.exec(value);
      if (!match) return null;
      return {
        rgb: [Number(match[1]), Number(match[2]), Number(match[3])].map((part) => Math.max(0, Math.min(255, Math.round(part)))),
        alpha: match[4] === undefined ? 1 : Number(match[4]),
      };
    }

    function parsePx(value) {
      const number = Number.parseFloat(value);
      return Number.isFinite(number) ? number : 0;
    }

    function visualScale(el) {
      let scale = 1;
      for (let node = el; node && node.nodeType === 1; node = node.parentElement) {
        const transform = getComputedStyle(node).transform;
        if (!transform || transform === "none") continue;
        const match = /matrix\(([^)]+)\)/.exec(transform);
        if (!match) continue;
        const parts = match[1].split(",").map((part) => Number(part.trim()));
        if (parts.length >= 2) scale *= Math.hypot(parts[0], parts[1]) || 1;
      }
      return scale || 1;
    }

    function isMono(family, el) {
      const name = (family || "").toLowerCase();
      const hints = ["mono", "menlo", "monaco", "consolas", "courier", "cascadia", "inconsolata", "jetbrains"];
      if (hints.some((hint) => name.includes(hint))) return true;
      return !!el.closest("code, pre, marp-pre, kbd, samp");
    }
  });

  if (!measured || !measured.slides.length) {
    throw new Error("md2pptx: Marp did not render any slides.");
  }

  for (const slide of measured.slides) {
    for (const raster of slide.rasters) {
      const handle = await page.$(`[data-raster="${raster.id}"]`);
      if (!handle) continue;
      const png = await handle.screenshot({ type: "png" });
      slide.images.push({
        src: `data:image/png;base64,${Buffer.from(png).toString("base64")}`,
        x: raster.x,
        y: raster.y,
        w: raster.w,
        h: raster.h,
        crop: [0, 0, 0, 0],
        behind: false,
      });
      await handle.dispose();
    }
    delete slide.rasters;
  }

  measured.slides.forEach((slide, index) => {
    slide.notes = (comments[index] || []).join("\n\n");
  });
  measured.width = layout.width * PX_TO_PT;
  measured.height = layout.height * PX_TO_PT;
  measured.warnings = [...themeWarnings, ...(measured.warnings || [])];
  return measured;
} finally {
  if (browser) await browser.close();
  rmSync(work, { recursive: true, force: true });
}
}

function invokedDirectly() {
  const entry = process.argv[1];
  if (!entry) return false;
  return import.meta.url === pathToFileURL(entry).href;
}

if (invokedDirectly()) {
  try {
    const measured = await measureMarkdown(process.argv[2], { html: process.argv.includes("--html") });
    process.stdout.write(JSON.stringify(measured));
  } catch (error) {
    process.stderr.write(`${error.message}\n`);
    process.exitCode = 1;
  }
}
