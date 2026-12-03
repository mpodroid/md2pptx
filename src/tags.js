// Tags the browser would treat as elements. Anything else is text, including
// an XML name the HTML parser does not know. html, head, body, and title are
// real elements, but inside a slide the parser drops them, so <HTML Title>
// would vanish instead of being read aloud as those characters.
const HTML_TAGS = new Set(
  `a abbr address area article aside audio b bdi bdo blockquote br button canvas caption cite code col colgroup data datalist dd del details dfn dialog div dl dt em embed fieldset figcaption figure footer form h1 h2 h3 h4 h5 h6 header hgroup hr i iframe img input ins kbd label legend li main map mark menu meter nav noscript object ol optgroup option output p picture pre progress q rp rt ruby s samp script search section select slot small source span strong style sub summary sup table tbody td template textarea tfoot th thead time tr track u ul var video wbr acronym applet big center dir font marquee nobr noembed param rb rtc strike tt`.split(
    " ",
  ),
);

const TAG = /<!--[\s\S]*?-->|<\?[\s\S]*?\?>|<!doctype\b[^>]*>|<\/?\s*([A-Za-z][A-Za-z0-9-]*)\b[^>]*>/gi;

export function escapeUnknownTags(markdown) {
  return splitCode(String(markdown))
    .map((part) => (part.code ? part.text : escapeText(part.text)))
    .join("");
}

function escapeText(text) {
  return text.replace(TAG, (full, name) => {
    if (!name) return full.startsWith("<!--") ? full : literal(full);
    return HTML_TAGS.has(name.toLowerCase()) ? full : literal(full);
  });
}

function literal(full) {
  return full.replaceAll("<", "&lt;").replaceAll(">", "&gt;");
}

function splitCode(markdown) {
  const pattern = /```[\s\S]*?```|~~~[\s\S]*?~~~|`[^`\n]*`/g;
  const parts = [];
  let last = 0;
  for (const match of markdown.matchAll(pattern)) {
    if (match.index > last) parts.push({ code: false, text: markdown.slice(last, match.index) });
    parts.push({ code: true, text: match[0] });
    last = match.index + match[0].length;
  }
  if (last < markdown.length || !parts.length) parts.push({ code: false, text: markdown.slice(last) });
  return parts;
}
