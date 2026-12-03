import assert from "node:assert/strict";
import { mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";
import { test } from "node:test";
import { Marp } from "@marp-team/marp-core";
import { main } from "../src/cli.js";
import { convertPptx } from "../src/convert.js";
import { writePptx } from "../src/write.js";

const CREAM = [247, 245, 240];
const PNG = Buffer.from(
  "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==",
  "base64",
);

test("a powerpoint file comes back as marp markdown", async () => {
  const root = await mkdtemp(path.join(tmpdir(), "md2pptx-"));
  try {
    const pptx = path.join(root, "deck.pptx");
    const markdown = path.join(root, "back.md");
    await writePptx(deck(), pptx);
    const report = await convertPptx(pptx, markdown);
    assert.equal(report.slides, 2);
    assert.deepEqual(report.warnings, []);
    const text = await readFile(markdown, "utf8");
    const slides = marpSlides(text);
    assert.equal(slides.length, 2);

    assert.match(slides[0], /<!-- _backgroundColor: #1e2761 -->/);
    assert.match(slides[0], /<!-- _color: #f7f5f0 -->/);
    assert.match(slides[0], /^# Shipping the Q3 plan$/m);
    assert.match(slides[0], /Launch moved to \*\*October 14\*\*/);
    assert.match(slides[0], /\*Keep the freeze\*/);
    assert.match(slides[0], /Tom & Jerry/);
    assert.match(slides[0], /\[site\]\(https:\/\/example.com\/a\)/);
    assert.match(slides[0], /Gap<br><br>here/);
    assert.match(slides[0], /^- Alpha<br>Beta$/m);
    assert.match(slides[0], /^- Second$/m);
    assert.match(slides[0], /^1\. First$/m);
    assert.match(slides[0], /^2\. Next$/m);
    assert.match(slides[0], /```\nfunction greet\(\)\nreturn name\n```/);
    assert.match(slides[0], /!\[\]\(back-media\/image1\.png\)/);
    assert.match(slides[0], /<!--\nSay the date\.\nBring the list\.\n-->/);
    assert.doesNotMatch(text, /^size:/m);

    assert.doesNotMatch(slides[1], /^# /m);
    assert.match(slides[1], /First heading/);
    assert.match(slides[1], /Second heading/);
    assert.match(slides[1], /Shared body/);
    assert.doesNotMatch(slides[1], /_backgroundColor/);

    const image = await readFile(path.join(root, "back-media", "image1.png"));
    assert.ok(image.length > 8);

    const rendered = new Marp().render(text);
    assert.equal(rendered.html.match(/<section/g).length, 2);
    assert.match(rendered.html, /Shipping the Q3 plan/);
    assert.match(rendered.html, /October 14/);
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});

test("a smaller powerpoint file keeps its slide size", async () => {
  const root = await mkdtemp(path.join(tmpdir(), "md2pptx-"));
  try {
    const pptx = path.join(root, "small.pptx");
    await writePptx(
      {
        width: 480,
        height: 270,
        slides: [slide([block("h1", "Half", 40)], CREAM, [255, 255, 255])],
      },
      pptx,
    );
    const report = await convertPptx(pptx);
    const text = await readFile(report.output, "utf8");
    assert.match(text, /^size: 640px 360px$/m);
    assert.match(text, /^# Half$/m);
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});

test("the cli writes markdown for a powerpoint file", async () => {
  const root = await mkdtemp(path.join(tmpdir(), "md2pptx-"));
  try {
    const pptx = path.join(root, "deck.pptx");
    const markdown = path.join(root, "out.md");
    await writePptx(
      {
        width: 960,
        height: 540,
        slides: [slide([block("h1", "From the cli", 40)], [0, 0, 0], [255, 255, 255])],
      },
      pptx,
    );
    assert.equal(await main([pptx, "-o", markdown]), 0);
    assert.match(await readFile(markdown, "utf8"), /^# From the cli$/m);
    assert.equal(await main([path.join(root, "missing.pptx")]), 1);
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});

function deck() {
  return {
    width: 960,
    height: 540,
    slides: [
      slide(
        [
          block("h1", "Shipping the Q3 plan", 40),
          {
            kind: "p",
            lines: [{ baseline: 90, runs: [run("Launch moved to ", 40), { ...run("October 14", 160), bold: true }] }],
          },
          { kind: "p", lines: [{ baseline: 120, runs: [{ ...run("Keep the freeze", 40), italic: true }] }] },
          block("p", "Tom & Jerry", 145),
          { kind: "p", lines: [{ baseline: 165, runs: [{ ...run("site", 40), link: "https://example.com/a" }] }] },
          block("p", "Gap<br><br>here", 180),
          {
            kind: "pre",
            lines: [
              { baseline: 320, runs: [{ ...run("function greet()", 40, 16), mono: true }] },
              { baseline: 340, runs: [{ ...run("return name", 40, 16), mono: true }] },
            ],
          },
        ],
        CREAM,
        [30, 39, 97],
        "Say the date.\nBring the list.",
        [picture()],
        [
          {
            marker: "disc",
            color: CREAM,
            items: [
              { markerX: 36, contentX: 60, lines: [{ baseline: 210, runs: [run("Alpha<br>Beta", 60)] }] },
              { markerX: 36, contentX: 60, lines: [{ baseline: 240, runs: [run("Second", 60)] }] },
            ],
          },
          {
            marker: "decimal",
            color: CREAM,
            items: [
              { markerX: 36, contentX: 60, lines: [{ baseline: 270, runs: [run("First", 60)] }] },
              { markerX: 36, contentX: 60, lines: [{ baseline: 300, runs: [run("Next", 60)] }] },
            ],
          },
        ],
      ),
      slide(
        [block("h1", "First heading", 40), block("h1", "Second heading", 80), block("p", "Shared body", 120)],
        [0, 0, 0],
        [255, 255, 255],
      ),
    ],
  };
}

function picture() {
  return {
    data: `image/png;base64,${PNG.toString("base64")}`,
    x: 700,
    y: 400,
    w: 80,
    h: 60,
    crop: [0, 0, 0, 0],
    behind: false,
  };
}

function slide(blocks, color, background, notes = "", pictures = [], lists = []) {
  for (const block of blocks) {
    for (const line of block.lines) {
      for (const item of line.runs) item.color = color;
    }
  }
  for (const list of lists) {
    for (const item of list.items) {
      for (const line of item.lines) {
        for (const run of line.runs) run.color = color;
      }
    }
  }
  return {
    background,
    vectors: [],
    pictures,
    lines: [],
    blocks,
    lists,
    notes,
  };
}

function block(kind, text, baseline) {
  return { kind, lines: [{ baseline, runs: [run(text, 40, kind.startsWith("h") ? 32 : 18)] }] };
}

function run(text, x0, size = 18) {
  return {
    text,
    size,
    color: [0, 0, 0],
    bold: false,
    italic: false,
    mono: false,
    family: "Arial",
    x0,
    x1: x0 + 80,
    link: null,
    highlight: null,
  };
}

function marpSlides(markdown) {
  const body = markdown.replace(/^---\n[\s\S]*?\n---\n*/, "");
  return body.split(/\n---\n/).map((slide) => slide.trim());
}
