import assert from "node:assert/strict";
import { test } from "node:test";
import { extendClassRules, markdownUsesClass } from "../src/classes.js";

test("a section class also matches an element that uses the class", () => {
  const css = extendClassRules(`
    svg > foreignObject > section.big-centered { text-align: center; font-size: 1.5em; }
    svg > foreignObject > section.big-centered { --marpit-root-font-size: 1.5em; }
    svg > foreignObject > section.big-centered h1 { color: red; }
    section.keep { color: blue; }
  `);
  const original = css.match(/section\.big-centered\s*\{([^}]*)\}/);
  assert.ok(original);
  assert.match(original[1], /text-align:\s*center/);
  assert.doesNotMatch(original[1], /display/);

  const copy = css.match(/section \.big-centered\s*\{([^}]*)\}/);
  assert.ok(copy);
  assert.match(copy[1], /text-align:\s*center/);
  assert.match(copy[1], /font-size:\s*1\.5em/);
  assert.match(copy[1], /display:\s*block/);
  assert.doesNotMatch(css, /section \.big-centered h1/);

  const color = css.match(/section \.keep\s*\{([^}]*)\}/);
  assert.ok(color);
  assert.match(color[1], /color:\s*blue/);
  assert.doesNotMatch(color[1], /display/);
});

test("a class rule that centers text becomes a block", () => {
  const css = extendClassRules("div.marpit > section .big-centered { text-align: center; font-size: 1.5em; }");
  const rule = css.match(/section \.big-centered\s*\{([^}]*)\}/);
  assert.ok(rule);
  assert.match(rule[1], /display:\s*block/);
  assert.match(rule[1], /font-size:\s*1\.5em/);
});

test("a class attribute turns on html, and a code sample does not", () => {
  assert.equal(markdownUsesClass('<span class="big-centered">hi</span>'), true);
  assert.equal(markdownUsesClass("<!-- _class: big-centered -->\n\n# Title"), false);
  assert.equal(markdownUsesClass("Use `class=\"big-centered\"` in prose."), false);
  assert.equal(
    markdownUsesClass("```html\n<span class=\"big-centered\">sample</span>\n```\n\n<b>literal</b>\n"),
    false,
  );
});
