// A style rule written as `section.classname` matches a slide, not the element
// that carries the class. Copy it onto that element. text-align has no effect
// on an inline span, so the copy is a block when the rule aligns text.
import postcss from "postcss";

const SECTION_CLASS = /section\.([\w-]+)\s*$/;

export function extendClassRules(css) {
  let root;
  try {
    root = postcss.parse(css);
  } catch {
    return css;
  }
  const pending = [];
  root.walkRules((rule) => {
    if (!rule.selectors) return;
    const extra = [];
    for (const selector of rule.selectors) {
      const match = selector.match(SECTION_CLASS);
      if (!match) continue;
      const descendant = `${selector.slice(0, match.index)}section .${match[1]}`;
      if (descendant === selector || rule.selectors.includes(descendant) || extra.includes(descendant)) continue;
      extra.push(descendant);
    }
    if (!extra.length) return;
    const clone = rule.clone({ selectors: extra });
    let hasAlign = false;
    let hasDisplay = false;
    clone.walkDecls((decl) => {
      if (decl.prop === "text-align") hasAlign = true;
      if (decl.prop === "display") hasDisplay = true;
    });
    if (hasAlign && !hasDisplay) clone.append({ prop: "display", value: "block" });
    pending.push([rule, clone]);
  });
  root.walkRules((rule) => {
    if (!rule.selectors?.every(subjectIsClass)) return;
    let hasAlign = false;
    let hasDisplay = false;
    rule.walkDecls((decl) => {
      if (decl.prop === "text-align") hasAlign = true;
      if (decl.prop === "display") hasDisplay = true;
    });
    if (hasAlign && !hasDisplay) rule.append({ prop: "display", value: "block" });
  });
  for (const [rule, clone] of pending) rule.after(clone);
  return root.toString();
}

function subjectIsClass(selector) {
  const subject = selector.trim().split(/\s*[>+~]\s*|\s+/).filter(Boolean).at(-1) || "";
  const base = subject.replace(/::[\w-]+(?:\([^)]*\))?/g, "").replace(/:[\w-]+(?:\([^)]*\))?/g, "");
  return /^\.[_a-zA-Z][\w-]*(?:\.[_a-zA-Z][\w-]*)*$/.test(base);
}

// A class attribute does nothing while Marp escapes the tag. Code samples stay text.
export function markdownUsesClass(markdown) {
  const stripped = String(markdown)
    .replace(/```[\s\S]*?```/g, "")
    .replace(/~~~[\s\S]*?~~~/g, "")
    .replace(/`[^`\n]*`/g, "");
  return /<[A-Za-z][^>]*\bclass\s*=/i.test(stripped);
}
