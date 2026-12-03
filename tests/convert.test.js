import assert from "node:assert/strict";
import { deflateSync } from "node:zlib";
import { existsSync } from "node:fs";
import { mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";
import { test } from "node:test";
import JSZip from "jszip";
import { main } from "../src/cli.js";
import { trackingHundredths } from "../src/geometry.js";
import { writePptx } from "../src/write.js";

const CHROME = [
  process.env.CHROME_PATH,
  "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
  "/Applications/Chromium.app/Contents/MacOS/Chromium",
  "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
].filter(Boolean);

test("tracking matches the PowerPoint gap rule", () => {
  assert.equal(trackingHundredths("October 14", 100, 109), 100);
  assert.equal(trackingHundredths("A", 10, 14), 0);
});

test("an ordered list is one numbered text box", async () => {
  const root = await mkdtemp(path.join(tmpdir(), "md2pptx-"));
  try {
    const file = path.join(root, "list.pptx");
    const run = textRun("First", 120);
    const second = textRun("Second", 158);
    await writePptx(
      {
        width: 960,
        height: 540,
        slides: [
          {
            background: [255, 255, 255],
            vectors: [],
            pictures: [],
            lines: [],
            blocks: [],
            notes: "",
            lists: [
              {
                marker: "decimal",
                color: [31, 35, 40],
                items: [
                  { markerX: 80, contentX: 100, lines: [{ baseline: 120, runs: [run] }] },
                  { markerX: 80, contentX: 100, lines: [{ baseline: 158, runs: [second] }] },
                ],
              },
            ],
          },
        ],
      },
      file,
    );
    const slides = await slideXml(file);
    assert.equal(slides.length, 1);
    const frames = shapes(slides[0]).filter((shape) => shape.includes("<a:t>"));
    assert.equal(frames.length, 1);
    const paragraphs = paras(frames[0]);
    assert.equal(paragraphs.length, 2);
    assert.match(paragraphs[0], /type="arabicPeriod"/);
    assert.match(paragraphs[1], /type="arabicPeriod"/);
    assert.match(paragraphs[1], /<a:t>Second<\/a:t>/);
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});

test("one top heading is the title and the other text is one box", async () => {
  const root = await mkdtemp(path.join(tmpdir(), "md2pptx-"));
  try {
    const file = path.join(root, "title.pptx");
    await writePptx(
      {
        width: 960,
        height: 540,
        slides: [
          {
            background: [255, 255, 255],
            vectors: [],
            pictures: [],
            lines: [],
            notes: "",
            blocks: [
              block("h1", "Only title", 70, 40),
              block("p", "Intro paragraph", 140, 40),
              {
                kind: "pre",
                lines: [
                  { baseline: 200, runs: [runAt("function", 80, 16)] },
                  { baseline: 220, runs: [runAt("return", 80, 16)] },
                ],
              },
              block("p", "After the list", 340, 70),
            ],
            lists: [
              {
                marker: "disc",
                color: [0, 0, 0],
                items: [{ markerX: 36, contentX: 60, lines: [{ baseline: 280, runs: [runAt("Item", 60)] }] }],
              },
            ],
          },
          {
            background: [255, 255, 255],
            vectors: [],
            pictures: [],
            lines: [],
            notes: "",
            blocks: [block("h1", "First heading", 70, 40), block("h1", "Second heading", 120, 40), block("p", "Shared body", 180, 40)],
            lists: [],
          },
          {
            background: [255, 255, 255],
            vectors: [],
            pictures: [],
            lines: [],
            notes: "",
            blocks: [block("h2", "Section", 70, 40), block("h3", "Detail", 130, 40), block("p", "Copy", 180, 40)],
            lists: [],
          },
        ],
      },
      file,
    );
    const slides = await slideXml(file);

    const title = shapes(slides[0]).filter((shape) => /<p:ph[^>]*type="title"/.test(shape));
    assert.equal(title.length, 1);
    assert.match(title[0], /Only title/);
    assert.doesNotMatch(title[0], /Intro paragraph/);
    const body = shapes(slides[0]).filter((shape) => /<p:ph[^>]*type="body"/.test(shape));
    assert.equal(body.length, 1);
    const bodyParas = paras(body[0]);
    assert.equal(bodyParas.length, 4);
    assert.match(bodyParas[0], /Intro paragraph/);
    assert.match(bodyParas[1], /function/);
    assert.match(bodyParas[1], /return/);
    assert.match(bodyParas[1], /<a:br\/>/);
    assert.match(bodyParas[2], /buChar/);
    assert.match(bodyParas[2], /Item/);
    assert.doesNotMatch(bodyParas[2], /After the list/);
    assert.match(bodyParas[3], /After the list/);
    assert.ok(marL(bodyParas[1]) > marL(bodyParas[0]) + 100000);

    assert.equal(shapes(slides[1]).filter((shape) => /type="title"/.test(shape)).length, 0);
    const merged = shapes(slides[1]).filter((shape) => shape.includes("<a:t>"));
    assert.equal(merged.length, 1);
    assert.match(merged[0], /First heading/);
    assert.match(merged[0], /Second heading/);
    assert.match(merged[0], /Shared body/);
    assert.equal(paras(merged[0]).length, 3);

    const section = shapes(slides[2]).find((shape) => /type="title"/.test(shape));
    assert.match(section, /Section/);
    assert.doesNotMatch(section, /Detail/);
    const under = shapes(slides[2]).find((shape) => /type="body"/.test(shape));
    assert.match(under, /Detail/);
    assert.match(under, /Copy/);
    assert.doesNotMatch(under, /Section/);
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});

test("standard layouts keep the measured title off the slide edge", async () => {
  const root = await mkdtemp(path.join(tmpdir(), "md2pptx-"));
  try {
    const file = path.join(root, "layouts.pptx");
    await writePptx(
      {
        width: 960,
        height: 540,
        slides: [slideWith([block("h1", "Only title", 70, 40), block("p", "Body copy", 140, 40)])],
      },
      file,
    );
    const zip = await JSZip.loadAsync(await readFile(file));
    const expected = [
      ["slideLayout1.xml", "title", "Title Slide"],
      ["slideLayout2.xml", "obj", "Title and Content"],
      ["slideLayout3.xml", "secHead", "Section Header"],
      ["slideLayout4.xml", "twoObj", "Two Content"],
      ["slideLayout5.xml", "twoTxTwoObj", "Comparison"],
      ["slideLayout6.xml", "titleOnly", "Title Only"],
      ["slideLayout7.xml", "blank", "Blank"],
      ["slideLayout8.xml", "objTx", "Content with Caption"],
      ["slideLayout9.xml", "picTx", "Picture with Caption"],
      ["slideLayout10.xml", "vertTx", "Title and Vertical Text"],
      ["slideLayout11.xml", "vertTitleAndTx", "Vertical Title and Text"],
    ];
    const types = await zip.file("[Content_Types].xml").async("string");
    for (const [name, type, title] of expected) {
      const xml = await zip.file(`ppt/slideLayouts/${name}`).async("string");
      assert.match(xml, new RegExp(`<p:sldLayout\\b[^>]*type="${type}"`));
      assert.match(xml, new RegExp(`<p:cSld name="${title}">`));
      assert.match(xml, /<a:noAutofit\/>/);
      assert.doesNotMatch(xml, /normAutofit/);
      assert.match(types, new RegExp(`PartName="/ppt/slideLayouts/${name}"`));
    }
    const master = await zip.file("ppt/slideMasters/slideMaster1.xml").async("string");
    assert.match(master, /<p:ph type="title"\/>/);
    assert.match(master, /<a:off x="838200" y="365125"\/><a:ext cx="10515600" cy="1325563"\/>/);
    assert.match(master, /<p:ph type="body" idx="1"\/>/);
    assert.match(master, /<a:lvl1pPr\b[^>]*algn="l"/);
    assert.doesNotMatch(master, /normAutofit/);
    const titleSlide = await zip.file("ppt/slideLayouts/slideLayout1.xml").async("string");
    assert.match(titleSlide, /<p:ph type="ctrTitle"\/>/);
    assert.match(titleSlide, /<a:off x="1524000" y="1122363"\/>/);
    const vertical = await zip.file("ppt/slideLayouts/slideLayout11.xml").async("string");
    assert.match(vertical, /<a:bodyPr vert="eaVert"/);
    const rels = await zip.file("ppt/slides/_rels/slide1.xml.rels").async("string");
    assert.match(rels, /Target="\.\.\/slideLayouts\/slideLayout7\.xml"/);
    const slides = await slideXml(file);
    const title = shapes(slides[0]).find((shape) => /<p:ph[^>]*type="title"/.test(shape));
    assert.match(title, /<a:off x="508000"/);
    assert.match(title, /sz="3200"/);
    assert.match(title, /<a:noAutofit\/>/);
    assert.doesNotMatch(title, /normAutofit/);
    const body = shapes(slides[0]).find((shape) => /<p:ph[^>]*type="body"/.test(shape));
    assert.match(body, /<a:noAutofit\/>/);
    assert.match(body, /Body copy/);

    const small = path.join(root, "small.pptx");
    await writePptx({ width: 480, height: 270, slides: [slideWith([])] }, small);
    const smallZip = await JSZip.loadAsync(await readFile(small));
    const smallMaster = await smallZip.file("ppt/slideMasters/slideMaster1.xml").async("string");
    assert.match(smallMaster, /<a:off x="419100" y="182563"\/>/);
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});

test("a br tag becomes a line break", async () => {
  const root = await mkdtemp(path.join(tmpdir(), "md2pptx-"));
  try {
    const file = path.join(root, "breaks.pptx");
    const code = { ...runAt("<br/>", 90), mono: true };
    await writePptx(
      {
        width: 960,
        height: 540,
        slides: [
          slideWith([block("p", "Hello<br/>world", 80, 40)]),
          slideWith([block("p", "Gap<br/><br/>here", 80, 40)]),
          slideWith([block("p", "Before<br />after", 80, 40)]),
          slideWith([{ kind: "pre", lines: [{ baseline: 80, runs: [runAt("use <br/> now", 40)] }] }]),
          slideWith([{ kind: "p", lines: [{ baseline: 80, runs: [runAt("See ", 40), code, runAt(" now", 130)] }] }]),
          slideWith(
            [],
            [
              {
                marker: "disc",
                color: [0, 0, 0],
                items: [{ markerX: 36, contentX: 60, lines: [{ baseline: 80, runs: [runAt("Alpha<br/>Beta", 60)] }] }],
              },
            ],
          ),
        ],
      },
      file,
    );
    const slides = await slideXml(file);
    const hello = textShapes(slides[0])[0];
    assert.equal(paras(hello).length, 1);
    assert.equal(breakCount(hello), 1);
    assert.match(hello, /Hello/);
    assert.match(hello, /world/);
    assert.doesNotMatch(hello, /&lt;br/);

    const gap = textShapes(slides[1])[0];
    assert.equal(paras(gap).length, 1);
    assert.equal(breakCount(gap), 2);
    assert.match(gap, /Gap/);
    assert.match(gap, /here/);
    assert.doesNotMatch(gap, /&lt;br/);

    const spaced = textShapes(slides[2])[0];
    assert.equal(breakCount(spaced), 1);
    assert.match(spaced, /Before/);
    assert.match(spaced, /after/);
    assert.doesNotMatch(spaced, /&lt;br/);

    const literal = textShapes(slides[3])[0];
    assert.equal(breakCount(literal), 0);
    assert.match(literal, /&lt;br\/&gt;/);

    const inline = textShapes(slides[4])[0];
    assert.equal(breakCount(inline), 0);
    assert.match(inline, /&lt;br\/&gt;/);
    assert.match(inline, /See /);

    const item = paras(textShapes(slides[5])[0])[0];
    assert.equal(breakCount(item), 1);
    assert.match(item, /Alpha/);
    assert.match(item, /Beta/);
    assert.match(item, /buChar/);
    assert.doesNotMatch(item, /&lt;br/);
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});

test("the cli rejects an unknown source", async () => {
  assert.equal(await main(["/tmp/deck.txt"]), 1);
});

test("markdown uses the Marp layout", { skip: chromeReady() ? false : "Node, Chrome, and npm install are required to measure Marp" }, async () => {
  const root = await mkdtemp(path.join(tmpdir(), "md2pptx-"));
  try {
    await writeFile(path.join(root, "chart.png"), solidPng(800, 600, 40, 90, 160));
    const deck = path.join(root, "deck.md");
    await writeFile(
      deck,
      [
        "---",
        "marp: true",
        "theme: default",
        "paginate: true",
        "---",
        "",
        "# Shipping the Q3 plan",
        "",
        "- Launch moved to **October 14**",
        "- Budget is $1.2M",
        "- Owners: Marco",
        "",
        "<!-- Keep this note with the handoff. -->",
        "",
        "---",
        "",
        "## A highlighted snippet",
        "",
        "```javascript",
        "function greet(name) {",
        "  return `Hello, ${name}`;",
        "}",
        "```",
        "",
        "Use `greet` at the edge.",
        "",
        "---",
        "",
        "![bg right:40%](chart.png)",
        "",
        "## Capacity",
        "",
        "The chart stays in the right column.",
        "",
        "---",
        "",
        "<!-- _class: lead -->",
        "<!-- _backgroundColor: #1e2761 -->",
        "<!-- _color: #f7f5f0 -->",
        "",
        "# Open questions",
        "",
      ].join("\n"),
    );
    assert.equal(await main([deck, "-o", path.join(root, "deck.pptx")]), 0);
    const file = path.join(root, "deck.pptx");
    const zip = await JSZip.loadAsync(await readFile(file));
    const presentation = await zip.file("ppt/presentation.xml").async("string");
    const size = presentation.match(/sldSz cx="(\d+)" cy="(\d+)"/);
    assert.ok(size);
    assert.ok(Math.abs(Number(size[1]) / 12700 - 960) < 0.5);
    assert.ok(Math.abs(Number(size[2]) / 12700 - 540) < 0.5);
    const slides = await slideXml(file);
    assert.equal(slides.length, 4);

    const titleShape = shapes(slides[0]).filter((shape) => /<p:ph[^>]*type="title"/.test(shape));
    assert.equal(titleShape.length, 1);
    assert.match(titleShape[0], /Shipping/);
    assert.doesNotMatch(titleShape[0], /October/);
    const title = runWith(titleShape[0], "Shipping");
    const titleColor = hexChannels(colorOf(title));
    assert.ok(titleColor[2] > titleColor[0]);
    const october = runWith(slides[0], "October");
    assert.match(october, /b="1"/);
    const lists = shapes(slides[0]).filter((shape) => /buChar|buAutoNum/.test(shape));
    assert.equal(lists.length, 1);
    const items = paras(lists[0]);
    assert.equal(items.length, 3);
    assert.match(items[0], /buChar/);
    assert.match(items[1], /Budget/);
    assert.doesNotMatch(slides[0], /prst="ellipse"/);
    const notes = await notesText(file);
    assert.match(notes, /Keep this note/);

    const snippetTitle = shapes(slides[1]).filter((shape) => /<p:ph[^>]*type="title"/.test(shape));
    assert.equal(snippetTitle.length, 1);
    assert.match(snippetTitle[0], /snippet/);
    assert.doesNotMatch(snippetTitle[0], /function/);
    const codeBlocks = shapes(slides[1]).filter((shape) => shape.includes("function") && shape.includes("greet"));
    assert.equal(codeBlocks.length, 1);
    assert.match(codeBlocks[0], /<p:ph[^>]*type="body"/);
    const codeParas = paras(codeBlocks[0]);
    const code = codeParas.find((para) => para.includes("function") && para.includes("return"));
    assert.ok(code);
    const functionRun = runWith(code, "function");
    const [red, green] = hexChannels(colorOf(functionRun));
    assert.ok(red > 160);
    assert.ok(green < 80);
    assert.match(functionRun, /typeface="Consolas"/);
    const sentence = codeParas.find((para) => para.includes("greet") && para.includes("edge"));
    assert.ok(sentence);
    const sentenceRuns = runs(sentence);
    assert.equal(sentenceRuns.length, 3);
    const greet = sentenceRuns.find((run) => run.includes("greet"));
    assert.match(greet, /typeface="Consolas"/);
    assert.match(greet, /highlight/);
    const spacing = greet.match(/\sspc="(-?\d+)"/);
    assert.ok(!spacing || Math.abs(Number(spacing[1])) < 200);
    assert.match(slides[1], /prst="roundRect"/);

    const pictures = [...slides[2].matchAll(/<p:pic>([\s\S]*?)<\/p:pic>/g)].map((match) => match[1]);
    assert.equal(pictures.length, 1);
    const placed = pictureBox(pictures[0]);
    assert.ok(Math.abs(placed.x / 12700 - 576) < 2);
    assert.ok(Math.abs(placed.w / 12700 - 384) < 2);
    assert.ok(Math.abs(placed.cropLeft - 0.233) < 0.03);
    assert.ok(Math.abs(placed.cropRight - 0.233) < 0.03);
    assert.match(slides[2], /Capacity/);

    const leadTitle = shapes(slides[3]).filter((shape) => /<p:ph[^>]*type="title"/.test(shape));
    assert.equal(leadTitle.length, 1);
    assert.match(leadTitle[0], /Open questions/);
    const lead = hexChannels(slides[3].match(/<p:bg>[\s\S]*?srgbClr val="([0-9A-F]{6})"/)[1]);
    assert.ok(lead[0] < 60);
    assert.ok(lead[2] > 80);
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});

test("a sized background keeps the image ratio", { skip: chromeReady() ? false : "Node, Chrome, and npm install are required to measure Marp" }, async () => {
  const root = await mkdtemp(path.join(tmpdir(), "md2pptx-"));
  try {
    await writeFile(path.join(root, "wide.png"), solidPng(800, 600, 40, 90, 160));
    await writeFile(path.join(root, "tall.png"), solidPng(600, 1200, 40, 90, 160));
    const deck = path.join(root, "deck.md");
    await writeFile(
      deck,
      ["---", "marp: true", "theme: default", "---", "", "![bg right 100%](wide.png)", "", "---", "", "![bg right 100%](tall.png)", ""].join("\n"),
    );
    assert.equal(await main([deck, "-o", path.join(root, "deck.pptx")]), 0);
    const slides = await slideXml(path.join(root, "deck.pptx"));
    assert.equal(slides.length, 2);

    const wide = pictures(slides[0]);
    assert.equal(wide.length, 1);
    const fitted = pictureBox(wide[0]);
    assert.ok(Math.abs(fitted.x / 12700 - 480) < 2);
    assert.ok(Math.abs(fitted.y / 12700 - 90) < 2);
    assert.ok(Math.abs(fitted.w / 12700 - 480) < 2);
    assert.ok(Math.abs(fitted.h / 12700 - 360) < 2);
    assert.ok(Math.abs(fitted.w / fitted.h - 800 / 600) < 0.02);
    assert.ok(fitted.cropLeft < 0.01 && fitted.cropRight < 0.01 && fitted.cropTop < 0.01 && fitted.cropBottom < 0.01);

    const tall = pictures(slides[1]);
    assert.equal(tall.length, 1);
    const cropped = pictureBox(tall[0]);
    assert.ok(Math.abs(cropped.x / 12700 - 480) < 2);
    assert.ok(Math.abs(cropped.y / 12700) < 2);
    assert.ok(Math.abs(cropped.w / 12700 - 480) < 2);
    assert.ok(Math.abs(cropped.h / 12700 - 540) < 2);
    assert.ok(cropped.cropLeft < 0.01 && cropped.cropRight < 0.01);
    assert.ok(Math.abs(cropped.cropTop - 0.219) < 0.03);
    assert.ok(Math.abs(cropped.cropBottom - 0.219) < 0.03);
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});

test("a style-section class styles the element that uses it", { skip: chromeReady() ? false : "Node, Chrome, and npm install are required to measure Marp" }, async () => {
  const root = await mkdtemp(path.join(tmpdir(), "md2pptx-"));
  try {
    const deck = path.join(root, "class.md");
    await writeFile(
      deck,
      [
        "---",
        "marp: true",
        "theme: default",
        "style: |",
        "  section.big-centered {",
        "    text-align: center;",
        "    font-size: 1.5em;",
        "  }",
        "---",
        "",
        "# Title stays put",
        "",
        '<span class="big-centered">',
        "Centered subtitle",
        "</span>",
        "",
        "---",
        "",
        "# Next",
        "",
        "A normal paragraph.",
        "",
      ].join("\n"),
    );
    assert.equal(await main([deck, "-o", path.join(root, "class.pptx")]), 0);
    const slides = await slideXml(path.join(root, "class.pptx"));
    assert.equal(slides.length, 2);
    assert.doesNotMatch(slides[0], /&lt;span/);
    assert.doesNotMatch(slides[0], /big-centered/);

    const title = shapes(slides[0]).find((shape) => /<p:ph[^>]*type="title"/.test(shape));
    assert.ok(title);
    assert.match(title, /Title stays put/);
    const titleBox = shapeBox(title);
    assert.ok(titleBox.w / 12700 < 500);

    const subtitle = shapes(slides[0]).find((shape) => shape.includes("Centered subtitle"));
    assert.ok(subtitle);
    assert.match(subtitle, /<p:ph[^>]*type="body"/);
    assert.match(subtitle, /algn="ctr"/);
    const size = fontSize(runWith(subtitle, "Centered"));
    assert.ok(size > 30 && size < 36, `subtitle size ${size}`);
    const box = shapeBox(subtitle);
    assert.ok(box.x / 12700 < 150, `subtitle x ${box.x / 12700}`);
    assert.ok(box.w / 12700 > 600, `subtitle w ${box.w / 12700}`);
    const mid = (box.x + box.w / 2) / 12700;
    assert.ok(Math.abs(mid - 480) < 20, `subtitle mid ${mid}`);

    const body = runWith(slides[1], "normal");
    const bodySize = fontSize(body);
    assert.ok(bodySize < 26, `body size ${bodySize}`);
    assert.ok(size > bodySize * 1.4);
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});

test("a custom theme css file is the slide style", { skip: chromeReady() ? false : "Node, Chrome, and npm install are required to measure Marp" }, async () => {
  const root = await mkdtemp(path.join(tmpdir(), "md2pptx-"));
  try {
    await writeFile(
      path.join(root, "brand.css"),
      [
        "/* @theme brand */",
        "section {",
        "  background: #112233;",
        "  color: #f4e1c1;",
        "  font-size: 40px;",
        "  width: 800px;",
        "  height: 600px;",
        "  padding: 40px;",
        "}",
        "h1 { color: #ffcc00; }",
        "",
      ].join("\n"),
    );
    const deck = path.join(root, "deck.md");
    await writeFile(deck, ["---", "marp: true", "theme: brand", "---", "", "# Branded title", ""].join("\n"));
    assert.equal(await main([deck, "-o", path.join(root, "deck.pptx")]), 0);
    const file = path.join(root, "deck.pptx");
    const zip = await JSZip.loadAsync(await readFile(file));
    const presentation = await zip.file("ppt/presentation.xml").async("string");
    const size = presentation.match(/sldSz cx="(\d+)" cy="(\d+)"/);
    assert.ok(size);
    assert.ok(Math.abs(Number(size[1]) / 12700 - 600) < 1);
    assert.ok(Math.abs(Number(size[2]) / 12700 - 450) < 1);
    const slides = await slideXml(file);
    const background = hexChannels(slides[0].match(/<p:bg>[\s\S]*?srgbClr val="([0-9A-F]{6})"/)[1]);
    assert.ok(background[2] > background[0] + 20);
    assert.ok(background[0] < 40);
    const title = runWith(slides[0], "Branded");
    const ink = hexChannels(colorOf(title));
    assert.ok(ink[0] > 200 && ink[1] > 150 && ink[2] < 40);
    assert.ok(fontSize(title) > 40);
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});

test("a class-only theme keeps the default slide style", { skip: chromeReady() ? false : "Node, Chrome, and npm install are required to measure Marp" }, async () => {
  const root = await mkdtemp(path.join(tmpdir(), "md2pptx-"));
  try {
    const theme = path.join(root, "orange.css");
    await writeFile(
      theme,
      ["/* @theme orange */", ".big-centered {", "  text-align: center;", "  font-size: 1.5em;", "  font-weight: bold;", "}", ""].join("\n"),
    );
    const deck = path.join(root, "deck.md");
    await writeFile(
      deck,
      ["---", "marp: true", "theme: orange", "---", "", "# Shipping the Q3 plan", "", '<span class="big-centered">', "A short deck for people who edit in PowerPoint", "</span>", ""].join("\n"),
    );
    assert.equal(await main([deck, "--theme-set", theme, "-o", path.join(root, "deck.pptx")]), 0);
    const file = path.join(root, "deck.pptx");
    const zip = await JSZip.loadAsync(await readFile(file));
    const presentation = await zip.file("ppt/presentation.xml").async("string");
    const size = presentation.match(/sldSz cx="(\d+)" cy="(\d+)"/);
    assert.ok(Math.abs(Number(size[1]) / 12700 - 960) < 1);
    assert.ok(Math.abs(Number(size[2]) / 12700 - 540) < 1);
    const slides = await slideXml(file);
    assert.doesNotMatch(slides[0], /&lt;span/);
    const title = runWith(slides[0], "Shipping");
    const titleInk = hexChannels(colorOf(title));
    assert.ok(titleInk[2] > titleInk[0]);
    assert.ok(fontSize(title) > 30);
    const subtitle = shapes(slides[0]).find((shape) => shape.includes("short deck"));
    assert.ok(subtitle);
    assert.match(subtitle, /algn="ctr"/);
    const run = runWith(subtitle, "short deck");
    assert.match(run, /b="1"/);
    const subtitleSize = fontSize(run);
    assert.ok(subtitleSize > 30 && subtitleSize < 36, `subtitle size ${subtitleSize}`);
    const box = shapeBox(subtitle);
    assert.ok(box.w / 12700 > 600);
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});

test("a non-html tag is written as text", { skip: chromeReady() ? false : "Node, Chrome, and npm install are required to measure Marp" }, async () => {
  const root = await mkdtemp(path.join(tmpdir(), "md2pptx-"));
  try {
    const deck = path.join(root, "deck.md");
    await writeFile(
      deck,
      ["---", "marp: true", "---", "", "# <HTML Title>", "", '<span class="big-centered">Kept</span>', "", "Before <notatag>inside</notatag> after", ""].join("\n"),
    );
    assert.equal(await main([deck, "-o", path.join(root, "deck.pptx")]), 0);
    const slides = await slideXml(path.join(root, "deck.pptx"));
    const title = shapes(slides[0]).find((shape) => /<p:ph[^>]*type="title"/.test(shape));
    assert.ok(title);
    assert.match(title, /&lt;HTML Title&gt;/);
    assert.doesNotMatch(slides[0], /&lt;span/);
    assert.match(slides[0], /Kept/);
    assert.match(slides[0], /&lt;notatag&gt;/);
    assert.match(slides[0], /inside/);
    assert.match(slides[0], /&lt;\/notatag&gt;/);
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});

function runAt(text, x0 = 100, size = 22) {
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

function slideWith(blocks, lists = []) {
  return {
    background: [255, 255, 255],
    vectors: [],
    pictures: [],
    lines: [],
    notes: "",
    blocks,
    lists,
  };
}

function breakCount(xml) {
  return [...xml.matchAll(/<a:br\/>/g)].length;
}

function textShapes(xml) {
  return shapes(xml).filter((shape) => shape.includes("<a:t>"));
}

function block(kind, text, baseline, x0) {
  return { kind, lines: [{ baseline, runs: [runAt(text, x0, kind.startsWith("h") ? 32 : 18)] }] };
}

function marL(xml) {
  const match = xml.match(/marL="(-?\d+)"/);
  return match ? Number(match[1]) : 0;
}

function textRun(text, baseline) {
  return {
    text,
    size: 22,
    color: [0, 0, 0],
    bold: false,
    italic: false,
    mono: false,
    family: "Arial",
    x0: 100,
    x1: 160,
    link: null,
    highlight: null,
    baseline,
  };
}

function chromeReady() {
  const modules = path.resolve("node_modules/@marp-team/marp-core");
  return existsSync(modules) && CHROME.some((candidate) => existsSync(candidate));
}

async function slideXml(file) {
  const zip = await JSZip.loadAsync(await readFile(file));
  const names = Object.keys(zip.files)
    .filter((name) => /^ppt\/slides\/slide\d+\.xml$/.test(name))
    .sort((a, b) => slideNumber(a) - slideNumber(b));
  return Promise.all(names.map((name) => zip.file(name).async("string")));
}

async function notesText(file) {
  const zip = await JSZip.loadAsync(await readFile(file));
  const names = Object.keys(zip.files).filter((name) => /^ppt\/notesSlides\/notesSlide\d+\.xml$/.test(name));
  const parts = await Promise.all(names.map((name) => zip.file(name).async("string")));
  return parts.join("\n");
}

function slideNumber(name) {
  return Number(name.match(/slide(\d+)\.xml/)[1]);
}

function shapes(xml) {
  return [...xml.matchAll(/<p:sp>([\s\S]*?)<\/p:sp>/g)].map((match) => match[1]);
}

function paras(xml) {
  return [...xml.matchAll(/<a:p>([\s\S]*?)<\/a:p>/g)].map((match) => match[1]);
}

function runs(xml) {
  return [...xml.matchAll(/<a:r>([\s\S]*?)<\/a:r>/g)].map((match) => match[1]);
}

function runWith(xml, text) {
  const found = runs(xml).find((run) => run.includes(`>${text}`) || run.includes(text));
  assert.ok(found, text);
  return found;
}

function colorOf(run) {
  const match = run.match(/srgbClr val="([0-9A-F]{6})"/);
  assert.ok(match);
  return match[1];
}

function hexChannels(hex) {
  return [0, 2, 4].map((index) => Number.parseInt(hex.slice(index, index + 2), 16));
}

function shapeBox(xml) {
  const off = xml.match(/<a:off x="(-?\d+)" y="(-?\d+)"/);
  const ext = xml.match(/<a:ext cx="(-?\d+)" cy="(-?\d+)"/);
  assert.ok(off && ext);
  return { x: Number(off[1]), w: Number(ext[1]) };
}

function fontSize(run) {
  const match = run.match(/\ssz="(\d+)"/);
  assert.ok(match);
  return Number(match[1]) / 100;
}

function pictures(xml) {
  return [...xml.matchAll(/<p:pic>([\s\S]*?)<\/p:pic>/g)].map((match) => match[1]);
}

function pictureBox(xml) {
  const off = xml.match(/<a:off x="(-?\d+)" y="(-?\d+)"/);
  const ext = xml.match(/<a:ext cx="(-?\d+)" cy="(-?\d+)"/);
  const crop = xml.match(/<a:srcRect l="(-?\d+)" r="(-?\d+)"(?: t="(-?\d+)" b="(-?\d+)")?/);
  assert.ok(off && ext);
  return {
    x: Number(off[1]),
    y: Number(off[2]),
    w: Number(ext[1]),
    h: Number(ext[2]),
    cropLeft: crop ? Number(crop[1]) / 100000 : 0,
    cropRight: crop ? Number(crop[2]) / 100000 : 0,
    cropTop: crop && crop[3] ? Number(crop[3]) / 100000 : 0,
    cropBottom: crop && crop[4] ? Number(crop[4]) / 100000 : 0,
  };
}

function solidPng(width, height, r, g, b) {
  const row = Buffer.alloc(1 + width * 3);
  for (let x = 0; x < width; x += 1) {
    row[1 + x * 3] = r;
    row[2 + x * 3] = g;
    row[3 + x * 3] = b;
  }
  const raw = Buffer.alloc(row.length * height);
  for (let y = 0; y < height; y += 1) row.copy(raw, y * row.length);
  const signature = Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]);
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(width, 0);
  ihdr.writeUInt32BE(height, 4);
  ihdr[8] = 8;
  ihdr[9] = 2;
  return Buffer.concat([
    signature,
    chunk("IHDR", ihdr),
    chunk("IDAT", deflateSync(raw)),
    chunk("IEND", Buffer.alloc(0)),
  ]);
}

function chunk(type, data) {
  const length = Buffer.alloc(4);
  length.writeUInt32BE(data.length);
  const body = Buffer.concat([Buffer.from(type), data]);
  const crc = Buffer.alloc(4);
  crc.writeUInt32BE(crc32(body));
  return Buffer.concat([length, body, crc]);
}

function crc32(buf) {
  let c = ~0;
  for (const byte of buf) {
    c ^= byte;
    for (let bit = 0; bit < 8; bit += 1) c = (c >>> 1) ^ (0xedb88320 & -(c & 1));
  }
  return ~c >>> 0;
}
