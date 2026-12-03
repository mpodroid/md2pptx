// A small reader for the Office XML this tool writes and for ordinary
// PowerPoint files. It keeps prefixes (`p:sp`, `a:t`) and text as-is.

export function parseXml(source) {
  const root = { name: "#doc", attrs: {}, children: [] };
  const stack = [root];
  const tokens = /<!--[\s\S]*?-->|<\?[\s\S]*?\?>|<([A-Za-z_][\w:.-]*)([^>]*?)(\/?)>|<\/([A-Za-z_][\w:.-]*)\s*>|([^<]+)/g;
  let match;
  while ((match = tokens.exec(source))) {
    const parent = stack.at(-1);
    if (match[1]) {
      const node = { name: match[1], attrs: attributes(match[2] || ""), children: [] };
      parent.children.push(node);
      if (!match[3]) stack.push(node);
    } else if (match[4]) {
      if (stack.length > 1) stack.pop();
    } else if (match[5]) {
      parent.children.push(decodeXml(match[5]));
    }
  }
  const elements = root.children.filter((child) => typeof child !== "string");
  return elements.length === 1 ? elements[0] : root;
}

export function elements(node, name) {
  if (!node) return [];
  return node.children.filter((child) => typeof child !== "string" && child.name === name);
}

export function first(node, name) {
  return elements(node, name)[0] || null;
}

export function textOf(node) {
  if (!node) return "";
  return node.children.filter((child) => typeof child === "string").join("");
}

function attributes(source) {
  const attrs = {};
  const pattern = /([A-Za-z_][\w:.-]*)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
  let match;
  while ((match = pattern.exec(source))) attrs[match[1]] = decodeXml(match[2] ?? match[3] ?? "");
  return attrs;
}

function decodeXml(value) {
  return value
    .replace(/&#x([0-9a-fA-F]+);/g, (_, hex) => String.fromCodePoint(Number.parseInt(hex, 16)))
    .replace(/&#(\d+);/g, (_, digits) => String.fromCodePoint(Number(digits)))
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, "&");
}
