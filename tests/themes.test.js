import assert from "node:assert/strict";
import { mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";
import { test } from "node:test";
import { Marp } from "@marp-team/marp-core";
import { declaredTheme, registerThemes, themeName, withBaseTheme } from "../src/themes.js";

const brand = `/* @theme brand */\nsection { background: #112233; width: 800px; height: 600px; }\n`;

test("the theme name is the last theme directive", () => {
  assert.equal(themeName("---\ntheme: brand\n---\n\n# Hi\n"), "brand");
  assert.equal(themeName("---\ntheme: default\n---\n\n<!-- theme: brand -->\n"), "brand");
  assert.equal(declaredTheme(brand), "brand");
  assert.equal(declaredTheme("section { color: red; }"), null);
});

test("a theme css file next to the deck is registered", async () => {
  const root = await mkdtemp(path.join(tmpdir(), "md2pptx-theme-"));
  try {
    await writeFile(path.join(root, "notes.css"), "/* not a theme */\nsection { color: red; }\n");
    await writeFile(path.join(root, "brand.css"), brand);
    const marp = new Marp();
    const warnings = registerThemes(marp, "---\ntheme: brand\n---\n\n# Hi\n", root, []);
    assert.deepEqual(warnings, []);
    assert.equal(marp.themeSet.has("brand"), true);
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});

test("a built-in theme is not replaced by a sibling css file", async () => {
  const root = await mkdtemp(path.join(tmpdir(), "md2pptx-theme-"));
  try {
    await writeFile(path.join(root, "brand.css"), brand);
    const marp = new Marp();
    const warnings = registerThemes(marp, "---\ntheme: default\n---\n", root, []);
    assert.deepEqual(warnings, []);
    assert.equal(marp.themeSet.has("brand"), false);
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});

test("a missing custom theme is reported", async () => {
  const root = await mkdtemp(path.join(tmpdir(), "md2pptx-theme-"));
  try {
    const marp = new Marp();
    const warnings = registerThemes(marp, "---\ntheme: brand\n---\n", root, []);
    assert.equal(warnings.length, 1);
    assert.match(warnings[0], /brand/);
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});

test("theme-set loads a css file that is not next to the deck", async () => {
  const root = await mkdtemp(path.join(tmpdir(), "md2pptx-theme-"));
  const elsewhere = await mkdtemp(path.join(tmpdir(), "md2pptx-themeset-"));
  try {
    const file = path.join(elsewhere, "brand.css");
    await writeFile(file, brand);
    const marp = new Marp();
    const warnings = registerThemes(marp, "---\ntheme: brand\n---\n", root, [file]);
    assert.deepEqual(warnings, []);
    assert.equal(marp.themeSet.has("brand"), true);
  } finally {
    await rm(root, { recursive: true, force: true });
    await rm(elsewhere, { recursive: true, force: true });
  }
});

test("a class-only theme keeps the default theme", () => {
  const orange = "/* @theme orange */\n.big-centered { text-align: center; font-size: 1.5em; }\n";
  const layered = withBaseTheme(orange);
  assert.match(layered, /@import-theme 'default'/);
  assert.equal(withBaseTheme(brand), brand);
  const marp = new Marp();
  marp.themeSet.add(layered);
  const { css } = marp.render("---\ntheme: orange\n---\n\n# Hi\n");
  assert.match(css, /big-centered/);
  assert.match(css, /-apple-system|fontStack-sansSerif/);
});

test("a theme file without @theme is rejected", async () => {
  const root = await mkdtemp(path.join(tmpdir(), "md2pptx-theme-"));
  try {
    const file = path.join(root, "plain.css");
    await writeFile(file, "section { color: red; }\n");
    const marp = new Marp();
    assert.throws(() => registerThemes(marp, "---\ntheme: default\n---\n", root, [file]), /@theme/);
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});
