#!/usr/bin/env node
import path from "node:path";
import { parseArgs } from "node:util";
import { pathToFileURL } from "node:url";
import { ConversionError, convertMarkdown, convertPptx } from "./convert.js";

const MARKDOWN = new Set([".md", ".markdown"]);
const POWERPOINT = new Set([".pptx"]);

export async function main(argv = process.argv.slice(2)) {
  let values;
  let positionals;
  try {
    ({ values, positionals } = parseArgs({
      args: argv,
      allowPositionals: true,
      options: {
        output: { type: "string", short: "o" },
        sans: { type: "string", default: "Arial" },
        mono: { type: "string", default: "Consolas" },
        html: { type: "boolean", default: false },
        "theme-set": { type: "string", multiple: true },
        help: { type: "boolean", short: "h", default: false },
      },
    }));
  } catch (error) {
    console.error(`md2pptx: ${error.message}`);
    return 1;
  }
  if (values.help) {
    console.log("md2pptx DECK.md [-o DECK.pptx] [--html] [--theme-set theme.css] [--sans Arial] [--mono Consolas]");
    console.log("md2pptx DECK.pptx [-o DECK.md]");
    return 0;
  }
  if (positionals.length !== 1) {
    console.error("md2pptx: Expected a .md or .pptx file.");
    return 1;
  }
  try {
    const suffix = path.extname(positionals[0]).toLowerCase();
    if (!MARKDOWN.has(suffix) && !POWERPOINT.has(suffix)) throw new ConversionError("Expected a .md or .pptx file.");
    const report = POWERPOINT.has(suffix)
      ? await convertPptx(positionals[0], values.output)
      : await convertMarkdown(positionals[0], values.output, {
        sans: values.sans,
        mono: values.mono,
        html: values.html,
        themeSet: values["theme-set"] || [],
      });
    console.log(`Wrote ${report.output} (${report.slides} slides)`);
    for (const warning of report.warnings) console.error(`warning: ${warning}`);
    return 0;
  } catch (error) {
    const message = error instanceof Error ? error.message : String(error);
    console.error(`md2pptx: ${message}`);
    return 1;
  }
}

function invokedDirectly() {
  const entry = process.argv[1];
  if (!entry) return false;
  return import.meta.url === pathToFileURL(entry).href;
}

if (invokedDirectly()) {
  process.exitCode = await main();
}
