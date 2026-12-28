// A Word file's tracked changes as a reviewer counts them, by kind and by author: one count for the folder's guide,
// a save's receipt and ao look, so that a reply can quote any of them.
import type { OpenDocument, RevisionEntry } from "@agentic-office/contracts";
import { packageParts } from "../../opc/index.ts";
import { attr, child, children, nameElements, otherForm, placesAmong, readDocument, type Named } from "../../wml/index.ts";
import { TOKEN } from "../../xml/index.ts";
import { formatChanges, showsWords } from "./formats.ts";
import { revisionsIn } from "./registry.ts";

/** The parts whose paragraphs hold tracked changes a reviewer goes through: the body, notes, headers and footers. */
const STORY = /wordprocessingml\.(?:document\.main|footnotes|endnotes|header|footer)\+xml$/u;
const REVISIONS: Readonly<Record<string, "ins" | "del">> = { "w:ins": "ins", "w:del": "del" };
const RUNS: ReadonlySet<string> = new Set(["w:r", "m:r"]);
const EQUATIONS: ReadonlySet<string> = new Set(["m:oMath", "m:oMathPara"]);

type Kind = "ins" | "del" | "move" | "format";

/** The changes counted so far, by kind and by author ("" where a change names none). */
export interface ChangeCount {
  readonly kinds: Readonly<Record<Kind, number>>;
  readonly authors: ReadonlyMap<string, number>;
  /** The authors of its insertions. */
  readonly typists: ReadonlySet<string>;
}
interface Tally {
  readonly kinds: Record<Kind, number>;
  readonly authors: Map<string, number>;
  readonly typists: Set<string>;
}

function tally(t: Tally, kind: Kind, author: string): void {
  t.kinds[kind] += 1;
  t.authors.set(author, (t.authors.get(author) ?? 0) + 1);
  if (kind === "ins") t.typists.add(author);
}

/** The insertions and deletions around `el` in its own paragraph, the outermost first; and that paragraph. */
function around(n: Named, el: number): { readonly revs: readonly number[]; readonly para: number } {
  const revs: number[] = [];
  let at = n.t.parent[el] ?? -1;
  for (; at >= 0 && n.name[at] !== "w:p"; at = n.t.parent[at] ?? -1)
    if (REVISIONS[n.name[at] ?? ""] !== undefined) revs.unshift(at);
  return { revs, para: at };
}

/**
 * Counted as a reviewer reads them: in each paragraph, the runs of words, objects and equations one after another
 * under a revision of one kind, author and date are one change. Runs under two, one author's deletion inside another's
 * insertion, are of both, and the insertion goes on past the words struck out of it. A text box the file holds in two
 * forms is read once.
 */
function wordsIn(n: Named, t: Tally): void {
  const last = new Map<number, ReadonlySet<string>>();
  for (const [from, to] of changedParas(n)) wordsFrom(n, from, to, last, t);
}

/** The outermost paragraphs that hold an insertion or a deletion of what is in them, first and last token; all, where one stands in none. */
function changedParas(n: Named): readonly (readonly [number, number])[] {
  const out: (readonly [number, number])[] = [];
  for (const rev of placesAmong(n, Object.keys(REVISIONS))) {
    if (n.t.kind[rev] !== TOKEN.start || rev < (out.at(-1)?.[1] ?? 0)) continue;
    let [para, passed] = [-1, false];
    for (let at = n.t.parent[rev] ?? -1; at >= 0; at = n.t.parent[at] ?? -1) {
      if (n.name[at] === "w:p") para = at;
      passed ||= otherForm(n, at);
    }
    if (para < 0) return [[0, n.t.count]];
    if (!passed) out.push([para, n.t.pair[para] ?? para]);
  }
  return out;
}

function wordsFrom(n: Named, from: number, to: number, last: Map<number, ReadonlySet<string>>, t: Tally): void {
  for (let el = from; el < to; el++) {
    const name = n.name[el] ?? "";
    if (name === "") continue;
    if (otherForm(n, el)) {
      el = n.t.pair[el] ?? el;
      continue;
    }
    if (!EQUATIONS.has(name) && !(RUNS.has(name) && showsWords(n, el))) continue;
    const { revs, para } = around(n, el);
    const keys = new Set<string>();
    for (const rev of revs) {
      const kind = REVISIONS[n.name[rev] ?? ""];
      if (kind === undefined) continue;
      const author = attr(n, rev, "w", "author") ?? "";
      const key = [kind, author, attr(n, rev, "w", "date") ?? ""].join("\u0000");
      if (last.get(para)?.has(key) !== true && !keys.has(key)) tally(t, kind, author);
      keys.add(key);
    }
    last.set(para, keys);
  }
}

const BREAKS: Partial<Record<RevisionEntry["kind"], "ins" | "del">> = {
  para_mark_insertion: "ins",
  para_mark_deletion: "del",
};

/** Whether a paragraph mark's revision is of a section break alone: its paragraph ends a section and holds no more. */
function ofBreak(n: Named, mark: number): boolean {
  const pPr = n.t.parent[n.t.parent[mark] ?? -1] ?? -1;
  const para = n.t.parent[pPr] ?? -1;
  return child(n, pPr, "w:sectPr") >= 0 && children(n, para).length === 1;
}

/**
 * The document's tracked changes: its words' as wordsIn reads them, a section break's, which holds none, a move once
 * with both its places, as Word's pane shows one and as the registry keeps it, and its formats' as formatChanges
 * groups them.
 */
export function changeCount(doc: OpenDocument): ChangeCount {
  const t: Tally = {
    kinds: { ins: 0, del: 0, move: 0, format: 0 },
    authors: new Map(),
    typists: new Set(),
  };
  for (const part of packageParts(doc)) {
    if (!STORY.test(part.contentType ?? "")) continue;
    if (part.xml !== null) wordsIn(nameElements(part.xml.tokens), t);
  }
  const wdoc = readDocument(doc);
  const { entries, named } = revisionsIn(wdoc);
  for (const e of entries) {
    if (e.story === "cmt") continue;
    if (e.kind === "move") tally(t, "move", e.author);
    const n = named.get(e.part);
    const kind = BREAKS[e.kind];
    const mark = e.elements[0]?.el ?? -1;
    if (kind !== undefined && n !== undefined && ofBreak(n, mark)) tally(t, kind, e.author);
  }
  for (const f of formatChanges(wdoc)) if (f.story !== "cmt") tally(t, "format", f.author);
  return t;
}
