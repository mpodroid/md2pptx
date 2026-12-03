import assert from "node:assert/strict";
import { test } from "node:test";
import { escapeUnknownTags } from "../src/tags.js";

test("a tag that is not html stays as text", () => {
  const source = [
    "# <HTML Title>",
    "",
    "<span class=\"big-centered\">",
    "Kept",
    "</span>",
    "",
    "See <notatag>inside</notatag> and <br/>",
    "",
    "<!-- _class: lead -->",
    "",
    "```xml",
    "<HTML Title>",
    "```",
    "",
    "Use `<widget/>` here.",
    "",
  ].join("\n");
  const escaped = escapeUnknownTags(source);
  assert.match(escaped, /# &lt;HTML Title&gt;/);
  assert.match(escaped, /<span class="big-centered">/);
  assert.match(escaped, /<\/span>/);
  assert.match(escaped, /&lt;notatag&gt;inside&lt;\/notatag&gt;/);
  assert.match(escaped, /<br\/>/);
  assert.match(escaped, /<!-- _class: lead -->/);
  assert.match(escaped, /```xml\n<HTML Title>\n```/);
  assert.match(escaped, /`<widget\/>`/);
});
