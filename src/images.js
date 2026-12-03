import { readFile } from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";

export async function loadImage(src) {
  const loaded = await readBytes(src);
  if (!loaded.bytes?.length) throw new Error("empty image");
  const mime = sniff(loaded.bytes, loaded.mime);
  return `${mime};base64,${loaded.bytes.toString("base64")}`;
}

export function shortSrc(src) {
  if (src.startsWith("data:")) return "embedded image";
  try {
    const name = path.basename(src.startsWith("file:") ? fileURLToPath(src) : new URL(src, "file:///").pathname);
    return decodeURIComponent(name) || "image";
  } catch {
    return "image";
  }
}

async function readBytes(src) {
  if (src.startsWith("data:")) {
    const comma = src.indexOf(",");
    const header = src.slice(5, comma);
    const data = src.slice(comma + 1);
    const mime = header.split(";")[0] || "image/png";
    const bytes = header.includes(";base64") ? Buffer.from(data, "base64") : Buffer.from(decodeURIComponent(data));
    return { bytes, mime };
  }
  if (src.startsWith("file:")) {
    const filePath = fileURLToPath(src);
    return { bytes: await readFile(filePath), mime: mimeFromPath(filePath) };
  }
  if (src.startsWith("http://") || src.startsWith("https://")) {
    const response = await fetch(src, { signal: AbortSignal.timeout(20000) });
    if (!response.ok) throw new Error(`HTTP ${response.status}`);
    const mime = (response.headers.get("content-type") || "image/png").split(";")[0];
    return { bytes: Buffer.from(await response.arrayBuffer()), mime };
  }
  return { bytes: await readFile(src), mime: mimeFromPath(src) };
}

function mimeFromPath(filePath) {
  const ext = path.extname(filePath).toLowerCase();
  if (ext === ".jpg" || ext === ".jpeg") return "image/jpeg";
  if (ext === ".gif") return "image/gif";
  if (ext === ".webp") return "image/webp";
  return "image/png";
}

function sniff(bytes, fallback) {
  if (bytes[0] === 0xff && bytes[1] === 0xd8) return "image/jpeg";
  if (bytes[0] === 0x89 && bytes[1] === 0x50) return "image/png";
  if (bytes[0] === 0x47 && bytes[1] === 0x49) return "image/gif";
  if (bytes[0] === 0x52 && bytes[1] === 0x49) return "image/webp";
  return fallback || "image/png";
}
