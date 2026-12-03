import { existsSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { openSync } from "fontkit";

// Distance from the text-box top to the baseline, as a fraction of the font size.
// Measured in PowerPoint for Mac with the box anchored to the top and all insets at 0.
const BASELINE_RATIO = {
  Arial: 0.96,
  Consolas: 0.93,
};

const opened = new Map();
const resolved = new Map();

export function baselineOffset(fontName, size) {
  const ratio = BASELINE_RATIO[fontName] ?? BASELINE_RATIO.Arial;
  return size * ratio;
}

export function measureWidth(text, fontName, size, bold, italic) {
  if (!text) return 0;
  const filePath = fontPath(fontName, bold, italic);
  const font = openFont(filePath);
  if (!font || !font.unitsPerEm) return null;
  const width = font.layout(text).advanceWidth;
  if (!Number.isFinite(width)) return null;
  return (width / font.unitsPerEm) * size;
}

function fontPath(name, bold, italic) {
  const key = `${name}\0${bold}\0${italic}`;
  if (resolved.has(key)) return resolved.get(key);
  const found = candidates(name, bold, italic).find((candidate) => existsSync(candidate)) || "";
  resolved.set(key, found);
  return found;
}

function openFont(filePath) {
  if (!filePath) return null;
  if (opened.has(filePath)) return opened.get(filePath);
  try {
    const font = openSync(filePath);
    opened.set(filePath, font);
    return font;
  } catch {
    opened.set(filePath, null);
    return null;
  }
}

function candidates(name, bold, italic) {
  const home = os.homedir();
  const office = "/Applications/Microsoft PowerPoint.app/Contents/Resources/DFonts";
  const win = "C:/Windows/Fonts";
  const mac = "/System/Library/Fonts/Supplemental";
  if (name === "Arial") {
    let leaf;
    if (bold && italic) leaf = ["Arial Bold Italic.ttf", "arialbi.ttf"];
    else if (bold) leaf = ["Arial Bold.ttf", "arialbd.ttf"];
    else if (italic) leaf = ["Arial Italic.ttf", "ariali.ttf"];
    else leaf = ["Arial.ttf", "arial.ttf"];
    return [...leaf.map((item) => path.join(mac, item)), ...leaf.map((item) => path.join(win, item))];
  }
  const short = {
    "false,false": ["Consolas.ttf", "Consola.ttf", "consola.ttf"],
    "true,false": ["Consolas Bold.ttf", "Consolab.ttf", "consolab.ttf"],
    "false,true": ["Consolas Italic.ttf", "Consolai.ttf", "consolai.ttf"],
    "true,true": ["Consolas Bold Italic.ttf", "Consolaz.ttf", "consolaz.ttf"],
  }[`${bold},${italic}`];
  const roots = [path.join(home, "Library/Fonts"), "/Library/Fonts", office, win];
  return roots.flatMap((root) => short.map((item) => path.join(root, item)));
}
