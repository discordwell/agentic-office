// A Word file made ready to send, step by step: each works on what the one before it left.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import {
  atomsIn,
  attr,
  attributesOf,
  authored,
  child,
  childElements,
  children,
  decideWhole,
  decodeAttribute,
  elementRange,
  escapeAttribute,
  localName,
  mainDocumentPart,
  namedPart,
  packageParts,
  partKey,
  partXml,
  PartPlan,
  readDocument,
  related,
  relationshipsOf,
  replaceParts,
  savePackage,
  spliceXml,
  tagName,
  usedParts,
  type Named,
  type PartEdit,
  type XmlSplice,
} from "@agentic-office/service/core";
import { hiddenRuns } from "../check/word.ts";
import type { CleanCopy } from "./types.ts";

interface Asked {
  readonly changes: CleanCopy["changes"];
  readonly keep: ReadonlySet<"comments" | "names" | "hidden">;
  readonly author: string | null;
  readonly now: Date;
}

const gone = (n: Named, el: number): XmlSplice => ({ ...elementRange(n.t, el), text: "" });

function replaced(doc: OpenDocument, edits: readonly PartEdit[]): OpenDocument {
  if (edits.length === 0) return doc;
  const r = replaceParts(doc, edits);
  if (!r.ok) throw new Error(`the copy's parts do not read: ${r.refusal.detail}`);
  return r.doc;
}
function planned(doc: OpenDocument, plan: (p: PartPlan) => void): OpenDocument {
  const p = new PartPlan(doc);
  plan(p);
  const r = p.build();
  if (!r.ok) throw new Error(`the copy's parts do not read: ${r.refusal.detail}`);
  return r.doc;
}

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

/** The words that do not show, taken from their runs, and hidden rows of a table. What a field keeps in hidden runs, as an entry of an index, stays. */
function withoutHidden(doc: OpenDocument): OpenDocument {
  const stories = new Map(readDocument(doc).stories.map((s) => [s.named, s] as const));
  return inStories(doc, (n) => {
    const rows: number[] = [];
    for (let i = 0; i < n.t.count; i++) {
      const row = n.name[i] === "w:hidden" ? (n.t.parent[n.t.parent[i] ?? -1] ?? -1) : -1;
      const table = n.t.parent[row] ?? -1;
      if (n.name[row] === "w:tr" && n.name[table] === "w:tbl" && children(n, table).some((c) => n.name[c] === "w:tr" && c !== row && !rows.includes(c))) rows.push(row);
    }
    const inRow = (el: number): boolean => rows.some((r) => el > r && el < (n.t.pair[r] ?? r));
    const texts = hiddenRuns(stories.get(n)?.blocks ?? []).filter((h) => !inRow(h.el));
    const words = new Set(texts.map((h) => h.el));
    const runs = [...new Set(texts.map((h) => h.run))].filter((run) => children(n, run).every((c) => n.name[c] === "w:rPr" || words.has(c)));
    return [...rows.map((r) => gone(n, r)), ...runs.map((r) => gone(n, r)), ...texts.filter((h) => !runs.includes(h.run)).map((h) => gone(n, h.el))];
  });
}

/** What the properties keep of who made the file, where, and how long it took. */
const OF_THE_MAKER = new Set(["Manager", "Company", "Template", "TotalTime", "HyperlinkBase"]);
/** What a mail program keeps in a file that was sent round. */
const OF_THE_MAIL = /^_(?:Author\w*|AdHocReviewCycleID|EmailSubject|PreviousAdHocReviewCycleID|ReviewingToolsShownOnce|NewReviewCycle)$/u;
const PATH = /="((?:[A-Za-z]:\\|\\\\\w|file:\/\/)[^"]*)"/gu;

function propertiesBare(doc: OpenDocument): PartEdit[] {
  return relationshipsOf(doc, null).flatMap((r): PartEdit[] => {
    const kind = /\/(extended|custom)-properties$/u.exec(r.type)?.[1];
    const read = r.part === null || kind === undefined ? undefined : partXml(doc, r.part);
    if (r.part === null || read?.ok !== true) return [];
    const t = read.xml.tokens;
    const nameOf = (el: number): string => decodeAttribute(attributesOf(t, el).find((a) => localName(a.name) === "name")?.raw ?? "");
    const goes = childElements(t, t.root).filter((el) => (kind === "extended" ? OF_THE_MAKER.has(localName(tagName(t, el))) : OF_THE_MAIL.test(nameOf(el))));
    return goes.length === 0 ? [] : [{ part: r.part, text: spliceXml(t.source, goes.map((el) => ({ ...elementRange(t, el), text: "" }))) }];
  });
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

/** A picture's name that is the path it was put in from is its file's name alone. */
function pathsBare(doc: OpenDocument): PartEdit[] {
  return packageParts(doc).flatMap(({ name, xml }): PartEdit[] => {
    if (xml === null || !name.startsWith("/word/") || name.endsWith(".rels")) return [];
    const text = xml.text.replace(PATH, (_, raw: string) => `="${escapeAttribute(decodeAttribute(raw).split(/[\\/]/u).at(-1) ?? "")}"`);
    return text === xml.text ? [] : [{ part: name, text }];
  });
}

function withoutNames(doc: OpenDocument, { author, now, changes, keep }: Asked): OpenDocument {
  const settings = settingsBare(doc);
  const edits = [...propertiesBare(doc), ...(settings === null || settings.cuts.length === 0 ? [] : [{ part: settings.part, text: spliceXml(settings.n.t.source, settings.cuts.map((el) => gone(settings.n, el))) }])];
  const bare = replaced(doc, edits);
  const renamed = replaced(bare, pathsBare(bare));
  const main = mainDocumentPart(renamed);
  const cut = planned(renamed, (p) => {
    for (const r of relationshipsOf(renamed, main)) if (r.type.endsWith("/people") && changes !== "keep" && !keep.has("comments")) p.unrelate(main, r.id);
    if (settings !== null) for (const r of relationshipsOf(renamed, settings.part)) if (/\/(?:attachedTemplate|mailMergeSource|mailMergeHeaderSource)$/u.test(r.type)) p.unrelate(settings.part, r.id);
  });
  return authored(cut, author, now);
}

/** The file's parts that nothing in it shows, its preview picture and its signatures. */
function withoutStrays(doc: OpenDocument): { readonly doc: OpenDocument; readonly signed: boolean } {
  const used = usedParts(doc);
  const own = relationshipsOf(doc, null);
  const signed = own.some((r) => r.type.endsWith("/digital-signature/origin"));
  const p = new PartPlan(doc);
  for (const r of own) if (/\/(?:metadata\/thumbnail|digital-signature\/origin)$/u.test(r.type)) p.unrelate(null, r.id);
  for (const { name } of packageParts(doc))
    if (!name.endsWith(".rels")) for (const r of relationshipsOf(doc, name)) if (r.part !== null && !used.has(partKey(r.part))) p.unrelate(name, r.id);
  const made = p.build(true);
  if (!made.ok) throw new Error(`the copy's parts do not read: ${made.refusal.detail}`);
  return { doc: made.doc, signed };
}

export function cleanWord(given: OpenDocument, asked: Asked): { readonly bytes: Uint8Array; readonly signed: boolean } {
  let doc = asked.changes === "keep" ? given : decideWhole(given, asked.changes);
  if (!asked.keep.has("comments")) doc = withoutComments(doc);
  if (!asked.keep.has("hidden")) doc = withoutHidden(doc);
  if (!asked.keep.has("names")) doc = withoutNames(doc, asked);
  const { doc: last, signed } = withoutStrays(doc);
  return { bytes: savePackage(last), signed };
}
