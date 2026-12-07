// A section's own headers and footers, as Word's Link to Previous turned off makes them: each header or footer the
// section shows from the section before is copied into a new part, related from the main part, with the section's
// reference to it. The copy shows what the section showed, so it is written untracked in either mode, as Word does;
// edits in it are then tracked as any header's. Its markup is the source's, less what may stand once in a document:
// bookmarks and comment marks go, revision, drawing and control ids are new, and the turn's own pending changes are
// stamped by the turn. Another author's pending change in the source is not copied: the copy is refused.
import type { AnchorId, HeadersAndFooters, OpId, PartName } from "@agentic-office/types";
import { ownStamp, type TurnStamp } from "@agentic-office/types";
import { mintForOp } from "../anchors/mint.ts";
import { markupAt } from "../constructs/xml.ts";
import { nextPartName, relationshipsOf, type NewRelationship } from "../opc/index.ts";
import { REVISION_ELEMENTS, revisionsIn } from "../revisions/registry/index.ts";
import type { RevisionIds } from "../revisions/write/index.ts";
import type { Named, WDoc } from "../wml/index.ts";
import { attributesOf, elementRange, localName, spliceXml, type XmlSplice } from "../xml/index.ts";
import type { Context } from "./targets.ts";
import type { Writer } from "./writer.ts";

export type HdrFtr = "hdr" | "ftr";

/** One header or footer the section shows from the section before, which it takes as its own. */
export interface OwnCopy {
  readonly which: HdrFtr;
  /** Its reference's w:type. */
  readonly kind: "default" | "first" | "even";
  /** The part the section shows, which the copy starts as. */
  readonly source: PartName;
  /** The source story's blocks in reading order, which the copy's blocks copy. */
  readonly from: readonly AnchorId[];
}

const WORDS: Readonly<Record<HdrFtr, string>> = { hdr: "header", ftr: "footer" };
const ML = "application/vnd.openxmlformats-officedocument.wordprocessingml";
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/** Which of a section's headers and footers a setup's `linked` or `own` names. */
export function kindsOf(x: HeadersAndFooters | undefined): ReadonlySet<HdrFtr> {
  if (x === undefined) return new Set();
  return new Set(x === true ? ["hdr", "ftr"] : [x === "header" ? "hdr" : "ftr"]);
}

/**
 * The copies that give section `section` (from 1) its own `wanted` kinds: one for each header or footer it shows from
 * the section before. A problem and the words to write instead when it shows none of a kind asked, since a new empty
 * one is not built, or when one holds another author's pending change.
 */
export function ownCopies(
  c: Context,
  section: number,
  wanted: ReadonlySet<HdrFtr>,
): { readonly copies: readonly OwnCopy[] } | { readonly problem: readonly [string, string] } {
  const copies: OwnCopy[] = [];
  const revisions = revisionsIn(c.wdoc).entries;
  const shownOf = (which: HdrFtr) =>
    c.bound.stories.flatMap((s) =>
      s.story.scope.startsWith(which)
        ? (s.story.shows ?? []).filter((p) => p.section === section).map((p) => ({ s, p }))
        : [],
    );
  const none = [...wanted].filter((which) => shownOf(which).length === 0);
  if (none.length > 0) {
    const what = none.map((which) => WORDS[which]);
    const shown = [...wanted].filter((which) => !none.includes(which));
    const problem = `section ${section} shows no ${what.join(" or ")}, and a save cannot make one where none shows`;
    const instead =
      shown[0] === undefined
        ? `the line without own ${what.join(" and ")}`
        : `own ${WORDS[shown[0]]} alone`;
    return { problem: [problem, instead] };
  }
  for (const which of wanted)
    for (const { s, p } of shownOf(which)) {
      if (!p.linked) continue;
      const part = s.story.part;
      if (revisions.some((r) => r.part === part && !ownStamp(c.stamp, r.author, r.date))) {
        const problem = `the ${WORDS[which]} section ${section} shows holds another author's pending change`;
        return { problem: [problem, "that change accepted or rejected first"] };
      }
      const kind = p.pages === "first" ? "first" : p.pages === "even" ? "even" : "default";
      copies.push({ which, kind, source: part, from: s.anchors });
    }
  return { copies };
}

/** Elements a copy leaves out: each names a mark that may stand only once in a document. */
const ONCE: ReadonlySet<string> = new Set([
  "w:bookmarkStart",
  "w:bookmarkEnd",
  "w:commentRangeStart",
  "w:commentRangeEnd",
  "w:commentReference",
]);

/** An attribute's value splice, found by its local name. */
function value(n: Named, el: number, local: string, text: string): XmlSplice[] {
  const a = attributesOf(n.t, el).find((x) => localName(x.name) === local);
  return a === undefined ? [] : [{ from: a.valueStart, to: a.valueEnd, text }];
}

/** The splice that takes an attribute out of a tag, the space before it included. */
function without(n: Named, el: number, local: string): XmlSplice[] {
  const a = attributesOf(n.t, el).find((x) => localName(x.name) === local);
  if (a === undefined) return [];
  const from = n.t.source.lastIndexOf(a.name, a.valueStart) - 1;
  return [{ from, to: a.valueEnd + 1, text: "" }];
}

/** The source part's markup as a copy's: see the head of this file. */
function copiedXml(n: Named, ids: RevisionIds, stamp: TurnStamp): string {
  const out: XmlSplice[] = [];
  const parent = (i: number): string => n.name[n.t.parent[i] ?? -1] ?? "";
  for (let i = 0; i < n.t.count; i++) {
    const name = n.name[i] ?? "";
    if (name === "") continue;
    if (ONCE.has(name)) {
      out.push({ ...elementRange(n.t, i), text: "" });
      continue;
    }
    if (REVISION_ELEMENTS.has(name))
      out.push(
        ...value(n, i, "id", String(ids.next())),
        ...value(n, i, "author", stamp.author),
        ...value(n, i, "date", stamp.date),
      );
    else if (name === "wp:docPr") out.push(...value(n, i, "id", String(ids.unrecorded())));
    else if (name === "w:id" && parent(i) === "w:sdtPr")
      out.push(...value(n, i, "val", String(ids.unrecorded())));
    out.push(...without(n, i, "paraId"), ...without(n, i, "textId"));
  }
  return spliceXml(n.t.source, out);
}

/**
 * Each copy written as a new part beside its source, related from the main part, with the source's relationships
 * under their ids, so its pictures and links resolve; its blocks declared by their new anchors. The references the
 * section's properties gain, as markup beside `sect` of `n`.
 */
export function writeCopies(
  w: Writer,
  wdoc: WDoc,
  op: OpId,
  copies: readonly OwnCopy[],
  at: { readonly n: Named; readonly sect: number; readonly part: PartName },
): string {
  const s = w.constructs;
  if (s === null) throw new RangeError("a copy needs the construct writer");
  const doc = s.host.state.doc;
  const m = markupAt(at.n, at.sect);
  let k = 0;
  return copies
    .map((copy) => {
      const source = wdoc.stories.find((x) => x.part === copy.source)?.named;
      if (source === undefined) throw new RangeError(`no story is written in ${copy.source}`);
      const dir = copy.source.slice(0, copy.source.lastIndexOf("/") + 1);
      const part = nextPartName(doc, dir, WORDS[copy.which], "xml", s.made);
      s.made.add(part.toLowerCase());
      const id = s.rels.next(at.part);
      s.fresh.push({ part, text: copiedXml(source, w.ids, w.ctx.stamp) });
      const rel = `${REL}/${WORDS[copy.which]}`;
      const type = `${ML}.${WORDS[copy.which]}+xml`;
      s.registry.push({ source: at.part, fresh: [{ name: part, rel, type, id }] });
      const also = relationshipsOf(doc, copy.source).map((r): NewRelationship =>
        r.external || r.part === null
          ? { type: r.type, url: r.target, id: r.id }
          : { type: r.type, part: r.part, id: r.id },
      );
      if (also.length > 0) s.registry.push({ source: part, fresh: [], also });
      const anchors = copy.from.map(() => {
        const a = mintForOp(w.ctx.proposal, op, k++, w.issued);
        w.issued.add(a);
        return a;
      });
      w.effect.copied.push({ op, part, from: copy.from, anchors });
      const ref = copy.which === "hdr" ? "headerReference" : "footerReference";
      return m.tag(
        ref,
        [
          ["w:type", copy.kind],
          ["r:id", id],
        ],
        true,
      );
    })
    .join("");
}
