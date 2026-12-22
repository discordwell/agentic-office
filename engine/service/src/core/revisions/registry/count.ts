// A Word file's tracked changes as a reviewer counts them, by kind and by author: one count for the folder's guide,
// a save's receipt and ao look, so that a reply can quote any of them.
import type { OpenDocument, RevisionEntry } from "@agentic-office/contracts";
import { packageParts } from "../../opc/index.ts";
import { attr, child, children, nameElements, otherForm, readDocument, type Named } from "../../wml/index.ts";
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
}
interface Tally {
  readonly kinds: Record<Kind, number>;
  readonly authors: Map<string, number>;
}

function tally(t: Tally, kind: Kind, author: string): void {
  t.kinds[kind] += 1;
  t.authors.set(author, (t.authors.get(author) ?? 0) + 1);
}

/** The insertion or deletion around `el` in its own paragraph, the innermost, or -1; and that paragraph. */
function around(n: Named, el: number): { readonly rev: number; readonly para: number } {
  let rev = -1;
  let at = n.t.parent[el] ?? -1;
  for (; at >= 0 && n.name[at] !== "w:p"; at = n.t.parent[at] ?? -1)
    if (rev < 0 && REVISIONS[n.name[at] ?? ""] !== undefined) rev = at;
  return { rev, para: at };
}

/**
 * Counted as a reviewer reads them: in each paragraph, the runs of words, objects and equations one after another
 * under revisions of one kind, author and date are one change, and the next one under another starts the next. A text
 * box the file holds in two forms is read once.
 */
function wordsIn(n: Named, t: Tally): void {
  const last = new Map<number, string>();
  for (let el = 0; el < n.t.count; el++) {
    const name = n.name[el] ?? "";
    if (name === "") continue;
    if (otherForm(n, el)) {
      el = n.t.pair[el] ?? el;
      continue;
    }
    if (!EQUATIONS.has(name) && !(RUNS.has(name) && showsWords(n, el))) continue;
    const { rev, para } = around(n, el);
    const kind = REVISIONS[n.name[rev] ?? ""];
    const author = kind === undefined ? "" : (attr(n, rev, "w", "author") ?? "");
    const key = kind === undefined ? "" : [kind, author, attr(n, rev, "w", "date") ?? ""].join("\u0000");
    if (kind !== undefined && last.get(para) !== key) tally(t, kind, author);
    last.set(para, key);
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
  const t: Tally = { kinds: { ins: 0, del: 0, move: 0, format: 0 }, authors: new Map() };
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
