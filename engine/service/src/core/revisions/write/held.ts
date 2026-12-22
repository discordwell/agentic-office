// A text edit of a paragraph that a content control stands round (wml/held.ts). Words beside the control, and words in
// its place, need it among the paragraph's own runs, as Word keeps a control beside text: it moves in there round the
// same content, and a control the edit takes out goes in a w:del as any inline one does.
import type { TurnStamp } from "@agentic-office/types";
import { PARAGRAPH_BREAK, type Region } from "../../ops/diff.ts";
import { child, holderOf } from "../../wml/index.ts";
import { elementRange, tagName, TOKEN, tokenText, type XmlSplice } from "../../xml/index.ts";
import type { RevisionIds } from "./ids.ts";
import { newRuns } from "./new-runs.ts";
import { insertionXml, type ParagraphEdit } from "./paragraph.ts";
import { deletedSource } from "./runs.ts";
import { closeRevision, openRevision, wAt } from "./xml.ts";

/** The element's start tag alone, a self-closed one opened. */
function openTag(e: ParagraphEdit, el: number): string {
  const tag = tokenText(e.n.t, el);
  return e.n.t.kind[el] === TOKEN.empty ? `${tag.slice(0, -2).trimEnd()}>` : tag;
}

/** The splice that writes the edit with the control moved in, or null where no control stands round the paragraph. */
export function heldSplices(
  e: ParagraphEdit,
  ids: RevisionIds,
  stamp: TurnStamp,
): XmlSplice[] | null {
  const control = holderOf(e.para);
  const { t } = e.n;
  const content = control?.props.content ?? -1;
  if (control === undefined || content < 0 || e.regions.some((r) => r.text.includes(PARAGRAPH_BREAK)))
    return null;
  const w = wAt(t, e.para.at);
  const p = e.para.at;
  const pPr = child(e.n, p, "w:pPr");
  const empty = t.kind[p] === TOKEN.empty;
  const pEnd = t.pair[p] ?? p;
  const first = pPr >= 0 ? (t.pair[pPr] ?? pPr) + 1 : p + 1;
  const at = (token: number): number => t.start[token] ?? t.source.length;
  const text = (from: number, to: number): string => t.source.slice(at(from), at(to));
  const contentEnd = t.pair[content] ?? content;
  // What stands between the control's content tag and the paragraph's own words, the words, and what follows them.
  const lead = empty ? `${text(content + 1, p)}${openTag(e, p)}` : text(content + 1, first);
  const trail = empty ? `</${tagName(t, p)}>${text(p + 1, contentEnd)}` : text(pEnd, contentEnd);
  const whole = e.regions.find((r) => r.from === 0 && r.to === e.layout.text.length && r.to > 0);
  const words = empty ? "" : whole === undefined ? text(first, pEnd) : deletedSource(e.n, first, pEnd);
  const range = elementRange(t, control.at);
  const moved = `${t.source.slice(range.from, at(content + 1))}${words}${t.source.slice(at(contentEnd), range.to)}`;
  const kept =
    whole === undefined
      ? moved
      : `${openRevision(w, "del", ids, stamp)}${moved}${closeRevision(w, "del")}`;
  const added = (rs: readonly Region[]): string =>
    rs
      .map((r) =>
        r.text === "" ? "" : insertionXml(w, newRuns(e, w, r, undefined, ids, stamp), false, ids, stamp),
      )
      .join("");
  const before = e.regions.filter((r) => r !== whole && r.to === 0);
  const after = e.regions.filter((r) => r === whole || r.from > 0);
  return [{ ...range, text: `${lead}${added(before)}${kept}${added(after)}${trail}` }];
}
