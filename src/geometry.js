/** PowerPoint run spacing, in hundredths of a point, so `text` ends up `target` wide.

Spacing is added once between each pair of characters. The result is clamped so a
missing glyph measurement cannot explode the line.
*/
export function trackingHundredths(text, measured, target) {
  const gaps = text.length - 1;
  if (gaps < 1 || measured <= 0 || target <= 0) return 0;
  const perPoint = (target - measured) / gaps;
  return Math.max(-1000, Math.min(1000, Math.round(perPoint * 100)));
}
