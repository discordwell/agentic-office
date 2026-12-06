// A chart axis's number format, written in place for a worksheet's chart and a slide's alike: its c:numFmt replaced, or
// one put before the first child the schema orders after it (ECMA-376 Part 1). A code is fixed (sourceLinked 0); null
// links the axis to its values' own format again, `source` written as the code a reader that does not follow the link
// uses.
import { childElements, elementRange, localName, tagName } from "../xml/access.ts";
import { escapeAttribute } from "../xml/escape.ts";
import type { XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";

/** An axis's children after c:numFmt, in the schema's order. */
const AFTER = ["majorTickMark", "minorTickMark", "tickLblPos", "spPr", "txPr", "crossAx"];

export function axisFormatSplice(
  t: XmlTokens,
  axis: number,
  code: string | null,
  source = "General",
): XmlSplice {
  const name = tagName(t, axis);
  const p = name.slice(0, name.length - localName(name).length);
  const text =
    code === null
      ? `<${p}numFmt formatCode="${escapeAttribute(source, '"')}" sourceLinked="1"/>`
      : `<${p}numFmt formatCode="${escapeAttribute(code, '"')}" sourceLinked="0"/>`;
  const kids = childElements(t, axis);
  const old = kids.find((k) => localName(tagName(t, k)) === "numFmt");
  if (old !== undefined) return { ...elementRange(t, old), text };
  const next = kids.find((k) => AFTER.includes(localName(tagName(t, k))));
  const at = next === undefined ? (t.start[t.pair[axis] ?? axis] ?? 0) : elementRange(t, next).from;
  return { from: at, to: at, text };
}
