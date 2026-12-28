// An older form field's fill written. A text field's words are a tracked deletion and insertion between its separate and
// end markers, in the look of the words it showed. A drop-down keeps its choice in w:result (ECMA-376 17.16.29), the
// entry's number from 0: no words of the text change, so it is direct in either mode, as Word tracks no choice.
import type { OpId } from "@agentic-office/types";
import { fieldToken } from "../projection/field-code.ts";
import { wAt, type W } from "../revisions/write/xml.ts";
import { attr, child, type Named } from "../wml/index.ts";
import { elementRange, type XmlSplice } from "../xml/index.ts";
import type { ConstructState } from "./host.ts";
import type { FieldPiece, OlderItem } from "./older.ts";
import { atomRange, inserted, replaceShown, valueProps } from "./write-fill.ts";

/** What Word shows in a text field that holds nothing: five en spaces. */
export const BLANK: string = "\u2002".repeat(5);

/** Where words go in a field that shows none: after its separate marker's run, else before its end's, with one. */
function intoField(n: Named, f: FieldPiece, w: W, xml: string): XmlSplice {
  for (let i = f.at; i < f.end; i++)
    if (n.name[i] === "w:fldChar" && attr(n, i, "w", "fldCharType") === "separate") {
      const at = elementRange(n.t, n.t.parent[i] ?? i).to;
      return { from: at, to: at, text: xml };
    }
  const at = n.t.start[f.end] ?? 0;
  const mark = `<${w.el("r")}><${w.el("fldChar")} ${w.el("fldCharType")}="separate"/></${w.el("r")}>`;
  return { from: at, to: at, text: `${mark}${xml}` };
}

function typedSplices(
  s: ConstructState,
  item: Extract<OlderItem, { k: "typed" }>,
  words: string,
): XmlSplice[] {
  const { n, field, layout } = item;
  const w = wAt(n.t, field.at);
  const first = layout.segments.find((x) => x.k === "text" || x.k === "char");
  const run = first?.k === "text" || first?.k === "char" ? first.leaf.run : field.at;
  const look = valueProps(s.host.wdoc.sheet, n, run);
  const replaced = replaceShown(s, n, w, layout, look, words);
  return replaced.length > 0 ? replaced : [intoField(n, field, w, inserted(s, w, look, words))];
}

function chosenSplices(item: Extract<OlderItem, { k: "chosen" }>): XmlSplice[] {
  const { n, list, entry } = item;
  const w = wAt(n.t, list);
  const text = `<${w.el("result")} ${w.el("val")}="${entry}"/>`;
  const had = child(n, list, "w:result");
  const at = n.t.start[list + 1] ?? 0;
  return [had >= 0 ? { ...elementRange(n.t, had), text } : { from: at, to: at, text }];
}

/** An older field's fill written, without what its line then reads. */
export const olderWritten = (s: ConstructState, item: OlderItem): XmlSplice[] =>
  item.k === "typed" ? typedSplices(s, item, olderWords(item)) : chosenSplices(item);
export const olderWords = (item: OlderItem): string => (item.k === "typed" && item.text === "" ? BLANK : item.text);

export function olderSplices(s: ConstructState, item: OlderItem, op: OpId): XmlSplice[] {
  const { n, field, target, para } = item;
  const words = olderWords(item);
  const range = atomRange(s, n, para, field.at);
  if (range !== null)
    s.region(target.anchor, op, target.block.body.k === "text" ? target.block.body.text : "", {
      ...range,
      text: fieldToken(field.instr, words),
    });
  return olderWritten(s, item);
}
