// A Word file made ready to send, step by step: each works on what the one before it left.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import {
  atomsIn,
  attr,
  authored,
  child,
  children,
  decideWhole,
  elementRange,
  mainDocumentPart,
  namedPart,
  readDocument,
  related,
  relationshipsOf,
  savePackage,
  spliceXml,
  styledProps,
  toggleOn,
  wVal,
  type Named,
  type PartEdit,
  type XmlSplice,
} from "@agentic-office/service/core";
import { hiddenEquations, hiddenRows, hiddenRuns } from "../check/word.ts";
import { chartBooksBare } from "./copy-charts.ts";
import { namesBare, planned, replaced, withoutStrays, type Asked, type Cleaned } from "./copy-office.ts";

const gone = (n: Named, el: number): XmlSplice => ({ ...elementRange(n.t, el), text: "" });

/** Each part that holds text, with the splices `of` finds in it made. */
function inStories(doc: OpenDocument, of: (n: Named) => readonly XmlSplice[]): OpenDocument {
  const edits = readDocument(doc).stories.flatMap(({ part, named }): PartEdit[] => {
    const splices = of(named);
    return splices.length === 0 ? [] : [{ part, text: spliceXml(named.t.source, splices) }];
  });
  return replaced(doc, edits);
}

const COMMENT_PARTS = /\/(?:comments|commentsExtended|commentsIds|commentsExtensible)$/u;
const MARKS = new Set(["w:commentRangeStart", "w:commentRangeEnd"]);

function withoutComments(doc: OpenDocument): OpenDocument {
  const bare = inStories(doc, (n) => {
    const out: XmlSplice[] = [];
    for (let i = 0; i < n.t.count; i++) {
      if (MARKS.has(n.name[i] ?? "")) out.push(gone(n, i));
      if (n.name[i] !== "w:commentReference") continue;
      const run = n.t.parent[i] ?? -1;
      const alone = n.name[run] === "w:r" && children(n, run).every((c) => c === i || n.name[c] === "w:rPr");
      out.push(gone(n, alone ? run : i));
    }
    return out;
  });
  const main = mainDocumentPart(bare);
  return planned(bare, (p) => {
    for (const r of relationshipsOf(bare, main)) if (COMMENT_PARTS.test(r.type)) p.unrelate(main, r.id);
  });
}

/** A run of a box's copy for old programs, which the model does not read: hidden by itself or by its styles. */
function hiddenInCopies(n: Named, sheet: ReturnType<typeof readDocument>["sheet"]): number[] {
  const out: number[] = [];
  for (let i = 0; i < n.t.count; i++) {
    if (n.name[i] !== "mc:Fallback") continue;
    const end = n.t.pair[i] ?? i;
    let style: string | null = sheet.defaultParagraph;
    for (let r = i; r < end; r++) {
      if (n.name[r] === "w:p") style = wVal(n, child(n, child(n, r, "w:pPr"), "w:pStyle")) ?? sheet.defaultParagraph;
      if (n.name[r] !== "w:r" || !children(n, r).some((c) => n.name[c] === "w:t")) continue;
      const rPr = child(n, r, "w:rPr");
      const own = child(n, rPr, "w:vanish");
      if (own >= 0 ? toggleOn(n, own) : styledProps(sheet, style, wVal(n, child(n, rPr, "w:rStyle")) ?? null).vanish === true) out.push(r);
    }
    i = end;
  }
  return out;
}

/** What does not show, words, notes, pictures, boxes and equations, and hidden rows of a table. What a field keeps in hidden runs, as an entry of an index, stays. */
function withoutHidden(doc: OpenDocument): OpenDocument {
  const wdoc = readDocument(doc);
  const stories = new Map(wdoc.stories.map((s) => [s.named, s] as const));
  const notes = new Set<string>();
  const bare = inStories(doc, (n) => {
    const rows = hiddenRows(n).filter((row, _, all) => {
      const table = n.t.parent[row] ?? -1;
      // A table keeps a row, or it would be none.
      return n.name[table] === "w:tbl" && children(n, table).some((c) => n.name[c] === "w:tr" && !all.includes(c));
    });
    const inRow = (el: number): boolean => rows.some((r) => el > r && el < (n.t.pair[r] ?? r));
    const held = hiddenRuns(stories.get(n)?.blocks ?? []).filter((h) => !inRow(h.el));
    for (const h of held) if (h.note !== undefined) notes.add(h.note);
    const own = new Set(held.map((h) => h.el));
    const runs = new Set([...held.filter((h) => n.name[h.run] === "w:r" && children(n, h.run).every((c) => n.name[c] === "w:rPr" || own.has(c))).map((h) => h.run), ...hiddenInCopies(n, wdoc.sheet).filter((r) => !inRow(r))]);
    const all = [...rows, ...runs, ...hiddenEquations(n).filter((e) => !inRow(e)), ...held.filter((h) => !runs.has(h.run)).map((h) => h.el)];
    // A box that goes takes with it what is hidden in it.
    return [...new Set(all)].filter((el) => !all.some((o) => o !== el && o < el && el < (n.t.pair[o] ?? o))).map((el) => gone(n, el));
  });
  return withoutNotes(bare, notes);
}

/** The notes whose marks went: "fn 3". */
function withoutNotes(doc: OpenDocument, notes: ReadonlySet<string>): OpenDocument {
  return notes.size === 0 ? doc : inStories(doc, (n) => children(n, n.t.root).filter((c) => notes.has(`${n.name[c] === "w:footnote" ? "fn" : n.name[c] === "w:endnote" ? "en" : ""} ${attr(n, c, "w", "id") ?? ""}`)).map((c) => gone(n, c)));
}

/** The settings without the template's place and the mail merge's list, and without variables that no field shows. */
function settingsBare(doc: OpenDocument): { readonly part: PartName; readonly n: Named; readonly cuts: readonly number[] } | null {
  const part = related(relationshipsOf(doc, mainDocumentPart(doc)), "settings");
  const n = namedPart(doc, part);
  if (part === null || n === null) return null;
  const codes = readDocument(doc).stories.map(({ named }) => atomsIn(named, named.t.root).flatMap((a) => (a.kind === "code" ? [a.text] : [])).join("")).join("\n");
  const variables = child(n, n.t.root, "w:docVars");
  const unshown = variables < 0 ? [] : children(n, variables).filter((c) => !codes.includes(attr(n, c, "w", "name") ?? ""));
  return { part, n, cuts: [child(n, n.t.root, "w:attachedTemplate"), child(n, n.t.root, "w:mailMerge"), ...unshown].filter((el) => el >= 0) };
}

function withoutNames(doc: OpenDocument, { author, now, changes, keep }: Asked): OpenDocument {
  const settings = settingsBare(doc);
  const cuts = settings === null || settings.cuts.length === 0 ? [] : [{ part: settings.part, text: spliceXml(settings.n.t.source, settings.cuts.map((el) => gone(settings.n, el))) }];
  const renamed = namesBare(replaced(doc, cuts));
  const main = mainDocumentPart(renamed);
  const cut = planned(renamed, (p) => {
    for (const r of relationshipsOf(renamed, main)) if (r.type.endsWith("/people") && changes !== "keep" && !keep.has("comments")) p.unrelate(main, r.id);
    if (settings !== null) for (const r of relationshipsOf(renamed, settings.part)) if (/\/(?:attachedTemplate|mailMergeSource|mailMergeHeaderSource)$/u.test(r.type)) p.unrelate(settings.part, r.id);
  });
  return authored(cut, author, now);
}

export function cleanWord(given: OpenDocument, asked: Asked): Cleaned {
  let doc = asked.changes === "keep" ? given : decideWhole(given, asked.changes);
  if (!asked.keep.has("comments")) doc = withoutComments(doc);
  if (!asked.keep.has("hidden")) doc = withoutHidden(doc);
  if (!asked.keep.has("names")) doc = withoutNames(doc, asked);
  const { doc: last, signed } = withoutStrays(chartBooksBare(doc, asked));
  return { bytes: savePackage(last), signed };
}
