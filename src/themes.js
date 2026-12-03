// A custom Marp theme is CSS that starts with `/* @theme name */`. The deck
// selects it with `theme: name`. Built-in themes are already registered.
import { existsSync, readdirSync, readFileSync, statSync } from "node:fs";
import path from "node:path";

const THEME_META = /@theme\s+([^\s*;]+)/;

export function themeName(markdown) {
  let name = null;
  const front = String(markdown).match(/^---\r?\n([\s\S]*?)\r?\n---/);
  if (front) {
    const line = front[1].match(/^theme:\s*['"]?([^\s'"]+)/m);
    if (line) name = line[1];
  }
  for (const match of String(markdown).matchAll(/<!--\s*theme:\s*['"]?([^\s'"]+)/g)) name = match[1];
  return name;
}

export function declaredTheme(css) {
  const match = String(css).match(THEME_META);
  return match ? match[1] : null;
}

export function registerThemes(marp, markdown, directory, themeSetPaths = []) {
  const warnings = [];
  for (const file of themeFiles(themeSetPaths, directory)) marp.themeSet.add(withBaseTheme(readTheme(file)));
  const requested = themeName(markdown);
  if (!requested || marp.themeSet.has(requested)) return warnings;
  const found = findThemeFile(directory, requested);
  if (!found) {
    warnings.push(`Theme "${requested}" was not found. Put the theme CSS next to the deck, or pass --theme-set.`);
    return warnings;
  }
  // Sibling themes stay available so this file can @import-theme another one.
  // A built-in name is left as Marp shipped it.
  for (const file of cssFiles(directory)) {
    const css = readFileSync(file, "utf8");
    const declared = declaredTheme(css);
    if (!declared || (marp.themeSet.has(declared) && declared !== requested)) continue;
    marp.themeSet.add(withBaseTheme(css));
  }
  return warnings;
}

export function findThemeFile(directory, name) {
  const matches = cssFiles(directory).filter((file) => declaredTheme(readFileSync(file, "utf8")) === name);
  const preferred = matches.find((file) => path.basename(file).toLowerCase() === `${name.toLowerCase()}.css`);
  return preferred || matches[0] || null;
}

function themeFiles(entries, directory) {
  const files = [];
  for (const entry of entries || []) {
    const resolved = resolveThemePath(entry, directory);
    if (!existsSync(resolved)) throw new Error(`No such theme file: ${resolved}`);
    const info = statSync(resolved);
    if (info.isDirectory()) {
      for (const file of cssFiles(resolved)) {
        if (declaredTheme(readFileSync(file, "utf8"))) files.push(file);
      }
    } else {
      files.push(resolved);
    }
  }
  return files;
}

function cssFiles(directory) {
  if (!existsSync(directory)) return [];
  return readdirSync(directory)
    .filter((name) => name.toLowerCase().endsWith(".css"))
    .sort()
    .map((name) => path.join(directory, name))
    .filter((file) => statSync(file).isFile());
}

// A file that only adds classes is not a full theme. Marp would otherwise drop
// default, gaia, or uncover and leave the bare slide scaffold.
function isOverlay(css) {
  const body = String(css).replace(/\/\*[\s\S]*?\*\//g, "");
  if (/@(?:import-theme|import)\b/.test(body)) return false;
  return !/(?:^|[^\w-])section\b/.test(body);
}

export function withBaseTheme(css) {
  if (!isOverlay(css)) return css;
  const marker = String(css).match(/\/\*\s*@theme\s+[^\s*;]+\s*\*\//);
  const line = "\n@import-theme 'default';\n";
  if (!marker) return `@import-theme 'default';\n${css}`;
  const at = marker.index + marker[0].length;
  return css.slice(0, at) + line + css.slice(at);
}

function readTheme(file) {
  const css = readFileSync(file, "utf8");
  if (!declaredTheme(css)) throw new Error(`${path.basename(file)} requires a /* @theme name */ comment.`);
  return css;
}

function resolveThemePath(entry, directory) {
  if (path.isAbsolute(entry)) return entry;
  const besideDeck = path.resolve(directory, entry);
  if (existsSync(besideDeck)) return besideDeck;
  return path.resolve(entry);
}
