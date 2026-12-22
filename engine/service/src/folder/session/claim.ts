// The claim put in v1's per-block terms before DocSession.finish judges it. Each `now` and each quote goes through
// the folder's inline parser into match text; a `now` its blocks do not hold is read again as the line typed, marks
// before its text and all. A ↳ line's words are not its block's text. A line's anchor stands for every block of that
// line this turn changed: a row's cells and cell paragraphs, or what an insert minted for a new row. A "+" claim
// pairs with a distinct line this turn inserted whose text holds its `now`. A moved line's anchor stands for the
// block it deleted, with "", and the block minted for it. A deleted line claimed with "(deleted)" or the like is
// claimed with "", and the result notes it. Each mismatch is then named by the folder's anchor again.
import type { ClaimedChange, ClaimMismatch, FinishInput } from "@agentic-office/contracts";
import type { ClaimedLine } from "@agentic-office/contracts/folder";
import { foldMap } from "@agentic-office/contracts/fold";
import type { AnchorId } from "@agentic-office/types";
import { matchText, tokensMatchText } from "@agentic-office/contracts/marks";
import { splitOutside } from "../docx/parse/cell.ts";
import { readContent } from "../docx/parse/line.ts";
import { ROW_LEAD } from "../docx/parse/table-words.ts";
import type { DocFolder } from "./types.ts";

export interface CoreClaim {
  readonly input: FinishInput;
  /** Each anchor the claim now names, to the folder's name for it. */
  readonly back: ReadonlyMap<string, string>;
  /** The `now` of each "+" claim no inserted line holds, in claim order. */
  readonly unpaired: readonly string[];
  readonly repaired: readonly Repaired[];
}

/** A deleted line's claim whose `now` said so in words, read as the deletion's "", by the anchor the agent wrote. */
export interface Repaired {
  readonly anchor: string;
  readonly now: string;
}

/** A `now` that says its line is gone, as "(deleted)" or "[removed]": its one reading is a deletion's "". */
const SAYS_GONE =
  /^[([<"'“]?(?:(?:line|paragraph|row|block) )?(?:deleted|removed)(?: (?:line|paragraph|row|block))?[)\]>"'”]?\.?$/iu;

const bare = (a: string): string => a.trim().replace(/^\{(.*)\}$/u, "$1");
const folded = (t: string): string => foldMap(t).folded;
const holds = (text: string | null, now: string): boolean =>
  text !== null && folded(text).includes(folded(now));

/** A block's match text in the document's latest rendering, or null for a block with none. */
function textOf(d: DocFolder, a: AnchorId): string | null {
  const b = d.base.blocks.get(a)?.block;
  return b !== undefined && "text" in b ? b.text : (d.net.get(a)?.last ?? null);
}

/** A line's text now: a block's, or a row's cells as body.md prints them, marks left out. */
function lineText(d: DocFolder, a: AnchorId): string | null {
  const cells = d.base.blocks.get(a)?.cells;
  if (cells === null || cells === undefined) return textOf(d, a);
  return `| ${cells.map((paras) => paras.map((p) => textOf(d, p) ?? "").join(" ¶ ")).join(" | ")} |`;
}

/** `now` read as a line of body.md: its anchor, meta, marker and label read off as the line grammar reads them. */
function typedLine(now: string): string | null {
  const read = readContent(now.trim().replace(/^\{[0-9a-z]{6}\} /u, ""), true).content;
  return read?.k === "block" ? tokensMatchText(read.text) : null;
}

/**
 * A claim's `now` as match text for the changed blocks of line `a`, a moved line's minted ones: a phrase of their
 * text, else the line as typed. The claims check judges it as it judges a typed claim.
 */
function nowOf(
  d: DocFolder | undefined,
  a: AnchorId,
  held: readonly AnchorId[],
  now: string,
): string {
  const said = matchText(now);
  if (d === undefined) return said;
  const minted = d.moved.get(a);
  const line = minted ?? a;
  const blocks = minted === undefined ? held : heldChanged(d, minted);
  const texts = (blocks.length === 0 ? [line] : blocks).map((x) => textOf(d, x));
  if (texts.some((t) => holds(t, said))) return said;
  const typed = typedLine(now);
  return typed !== null && texts.some((t) => holds(t, typed)) ? typed : said;
}

/** A block this turn changed: its text, or its comments, such as a reply on a row's cell. */
const changed = (d: DocFolder, a: AnchorId): boolean => {
  const n = d.net.get(a);
  return (n !== undefined && n.first !== n.last) || d.commented.has(a);
};

/** The blocks of line `a` that this turn changed, `a` first when it changed itself. */
export function heldChanged(d: DocFolder, a: AnchorId): AnchorId[] {
  const blocks = new Set([...d.net.keys(), ...d.commented]);
  const held = [...blocks].filter((x) => x !== a && d.heldBy.get(x) === a && changed(d, x));
  return changed(d, a) ? [a, ...held] : held;
}

/** A row line's text as body.md prints it, marks left out, holds `now`: a phrase of the row, not of one cell. */
function rowHolds(d: DocFolder, line: AnchorId, now: string): boolean {
  const cells = d.base.blocks.get(line)?.cells;
  const text = cells === null || cells === undefined ? null : lineText(d, line);
  const phrase = now
    .trim()
    .replace(/^\|\s*/u, "")
    .replace(/\s*\|$/u, "");
  return text !== null && phrase !== "" && holds(text, phrase);
}

/** Each cell paragraph of row `line` with its text, when `now` is that whole row line as body.md prints it; else null. */
function rowNow(d: DocFolder, line: AnchorId, now: string): Map<AnchorId, string> | null {
  const grid = d.base.blocks.get(line)?.cells;
  // A row line's [height …] before its first "|" is no cell's words.
  const row = now
    .trim()
    .replace(/^\{[0-9a-z]{6}\} /u, "")
    .replace(ROW_LEAD, "");
  if (grid === null || grid === undefined || !row.startsWith("| ") || !row.endsWith(" |"))
    return null;
  const cells = splitOutside(row.slice(2, -2), " | ");
  if (cells.length !== grid.length) return null;
  const out = new Map<AnchorId, string>();
  grid.forEach((paras, place) => {
    const written = splitOutside(cells[place] ?? "", " ¶ ");
    paras.forEach((p, i) => out.set(p, matchText(written[i] ?? "")));
  });
  return out;
}

/** One claimed line as the blocks it stands for: a row line gives each cell its own text; else `now` goes to the
 * block that holds it, and "" to the rest. */
function spread(
  d: DocFolder,
  c: ClaimedChange,
  line: AnchorId,
  anchors: readonly AnchorId[],
  now: string,
): ClaimedChange[] {
  const cells = rowNow(d, line, c.now);
  if (cells !== null) return anchors.map((a) => ({ ...c, anchor: a, now: cells.get(a) ?? "" }));
  const holder = anchors.find((a) => holds(textOf(d, a), now));
  // A phrase of the row line, as "| Tier 1" or "Day | Shift", is true of the row: each block it stands for is claimed
  // by its own text.
  if (holder === undefined && rowHolds(d, line, now))
    return anchors.map((a) => ({ ...c, anchor: a, now: textOf(d, a) ?? "" }));
  const first = holder ?? anchors.find((a) => textOf(d, a) !== null);
  return anchors.map((a) => ({ ...c, anchor: a, now: a === first ? now : "" }));
}

/** The paragraph a claim of a style by its name stands for: a style this turn's styles.md lines spaced, named as no
 * block is, or with doc styles.md. */
function styleOf(docs: readonly DocFolder[], a: string, doc: string | undefined): AnchorId | null {
  for (const d of docs) {
    const p = d.styled.get(a.toLowerCase());
    const isBlock = d.base.blocks.has(a as AnchorId) || d.heldBy.has(a as AnchorId);
    if (p !== undefined && (!isBlock || doc?.trim().endsWith("styles.md") === true)) return p;
  }
  return null;
}

/** Whether `doc` names this document: its file's name or id, its folder, or a file of its folder by any path. */
function names(d: DocFolder, doc: string): boolean {
  const p = doc.trim().replace(/\/+$/u, "");
  if (p === d.name || p === d.file || p === d.folder || p.endsWith(`/${d.folder}`)) return true;
  const at = p.lastIndexOf(`${d.folder}/`);
  const inner = at === 0 || p[at - 1] === "/" ? p.slice(at + d.folder.length + 1) : p;
  return d.base.files.some((f) => f.path === inner);
}

/** A `doc` that names no document, or names several by a file they share, is read by the anchor, as v1's check is. */
function docOf(
  docs: readonly DocFolder[],
  a: string,
  doc: string | undefined,
): DocFolder | undefined {
  const named = doc === undefined ? [] : docs.filter((d) => names(d, doc));
  const pick = named.length === 0 ? docs : named;
  return (
    pick.find((d) => d.base.blocks.has(a as AnchorId) || d.heldBy.has(a as AnchorId)) ?? pick[0]
  );
}

/** A claim's `now` as match text; a new table's ⟦table⟧ line is the core's, and names the table whole. */
function saidOf(
  d: DocFolder | undefined,
  a: AnchorId,
  lines: readonly AnchorId[],
  now: string,
): string {
  const table = d?.base.blocks.get(a)?.block.kind === "table";
  return table && now.trim().startsWith("⟦table") ? "" : nowOf(d, a, lines, now);
}

function edited(docs: readonly DocFolder[], changes: readonly ClaimedChange[]): CoreClaim {
  const out: ClaimedChange[] = [];
  const back = new Map<string, string>();
  const used = new Set<AnchorId>();
  const unpaired: string[] = [];
  const repaired: Repaired[] = [];
  const named = (
    c: ClaimedChange,
    line: AnchorId,
    anchors: readonly AnchorId[],
    now: string,
    as: string,
    d: DocFolder,
  ): void => {
    for (const x of spread(d, c, line, anchors, now)) out.push(x);
    for (const a of anchors) back.set(a, as);
  };
  for (const c of changes) {
    const a = bare(c.anchor);
    if (a === "+") continue;
    const style = styleOf(docs, a, c.doc);
    if (style !== null) {
      // A style styles.md spaced is claimed by its name: its op's paragraph, whose text the spacing left as it was.
      used.add(style);
      out.push({ ...c, anchor: style, now: "" });
      back.set(style, a);
      continue;
    }
    const d = docOf(docs, a, c.doc);
    const minted = d?.moved.get(a as AnchorId);
    const lines = d === undefined ? [] : heldChanged(d, a as AnchorId);
    const gone = lines.length > 0 && lines.every((x) => d?.net.get(x)?.last === null);
    const said = saidOf(d, a as AnchorId, lines, c.now);
    const now = gone && SAYS_GONE.test(said.trim()) ? "" : said;
    if (now !== said) repaired.push({ anchor: a, now: c.now });
    if (d !== undefined && minted !== undefined) {
      used.add(minted);
      out.push({ ...c, anchor: a, now: "" });
      back.set(a, a);
      const blocks = heldChanged(d, minted);
      named(c, minted, blocks.length === 0 ? [minted] : blocks, now, a, d);
    } else if (d !== undefined && lines.some((x) => x !== a)) {
      used.add(a as AnchorId);
      named(c, a as AnchorId, lines, now, a, d);
    } else {
      used.add(a as AnchorId);
      out.push({ ...c, anchor: a, now });
      back.set(a, a);
    }
  }
  for (const c of changes) {
    if (bare(c.anchor) !== "+") continue;
    const now = matchText(c.now);
    const pick = docs.flatMap((d) => d.inserted.map((line) => ({ d, line })));
    const hit = pick.find(
      ({ d, line }) =>
        !used.has(line) &&
        (heldChanged(d, line).some((x) => holds(textOf(d, x), now)) || rowHolds(d, line, now)),
    );
    if (hit === undefined) {
      unpaired.push(now);
      out.push({ ...c, anchor: "+", now });
      continue;
    }
    used.add(hit.line);
    named(c, hit.line, heldChanged(hit.d, hit.line), now, "+", hit.d);
  }
  return { input: { outcome: "edited", changes: out }, back, unpaired, repaired };
}

/** A gap named by a line's anchor names each block of that line too: a row's cells, which no line prints. */
function gapsOf(input: FinishInput, docs: readonly DocFolder[]): FinishInput {
  const notDone = input.notDone;
  if (notDone === undefined) return input;
  const held = (on: string): string[] =>
    docs.flatMap((d) => [...d.heldBy].flatMap(([x, line]) => (line === on && x !== on ? [x] : [])));
  return {
    ...input,
    notDone: notDone.flatMap((g) => [g, ...held(bare(g.on)).map((on) => ({ ...g, on }))]),
  };
}

/** The claim in v1's per-block terms; every field but the changes, gaps and evidence as the agent sent it. */
export function inCoreTerms(sent: FinishInput, docs: readonly DocFolder[]): CoreClaim {
  const input = gapsOf(sent, docs);
  if (input.outcome === "edited") {
    const e = edited(docs, input.changes ?? []);
    return { ...e, input: { ...input, changes: e.input.changes ?? [] } };
  }
  const q = input.question;
  if (input.outcome !== "asked" || q === undefined)
    return { input, back: new Map(), unpaired: [], repaired: [] };
  const back = new Map<string, string>();
  const evidence = q.evidence.map((e) => {
    const a = bare(e.anchor);
    const quote = matchText(e.quote);
    const d = docOf(docs, a, e.doc);
    const cell =
      d === undefined
        ? undefined
        : [...d.heldBy].find(
            ([x, line]) => line === a && x !== a && holds(textOf(d, x), quote),
          )?.[0];
    if (cell !== undefined) back.set(cell, a);
    return { ...e, anchor: cell ?? a, quote };
  });
  return { input: { ...input, question: { ...q, evidence } }, back, unpaired: [], repaired: [] };
}

/** Each line a mismatch names, with its text now and the ↳ lines this turn wrote under it: what a claim may quote. */
export function claimedLines(
  mismatches: readonly ClaimMismatch[],
  docs: readonly DocFolder[],
): ClaimedLine[] {
  const named = new Set(
    mismatches.flatMap((m) => ("anchor" in m && typeof m.anchor === "string" ? [m.anchor] : [])),
  );
  return docs.flatMap((d) =>
    [...named]
      .filter((a) => d.base.blocks.has(a as AnchorId) || d.net.has(a as AnchorId))
      .map((anchor) => ({
        anchor,
        text: lineText(d, anchor as AnchorId),
        attached: d.threads.get(anchor as AnchorId) ?? [],
      })),
  );
}

/** The finish's mismatches named by the folder's anchors: a block by its line's anchor, a "+" claim by "+". */
export function inFolderTerms(
  mismatches: readonly ClaimMismatch[],
  claim: CoreClaim,
  docs: readonly DocFolder[],
): ClaimMismatch[] {
  const lineOf = (a: string): AnchorId =>
    (claim.back.get(a) ??
      docs.map((d) => d.heldBy.get(a as AnchorId)).find((x) => x !== undefined) ??
      a) as AnchorId;
  const unpaired = [...claim.unpaired];
  const out = mismatches.map((m): ClaimMismatch => {
    // A "+" no new line holds went to the check as "+", which no block is: a text no changed block holds. Its kind
    // carries no anchor, since "+" is none and the result schema takes only anchors.
    if (m.kind === "claimed_not_changed" && m.anchor === "+")
      return { kind: "claimed_text_not_in_change", now: unpaired.shift() ?? "" };
    // A displaced operation is named by the line it was on, as the result that told of it named it.
    if (m.kind === "gap_not_disclosed" && !("tool" in m.gap))
      return { ...m, gap: { ...m.gap, anchor: lineOf(m.gap.anchor) } };
    return "anchor" in m && typeof m.anchor === "string" ? { ...m, anchor: lineOf(m.anchor) } : m;
  });
  const seen = new Set<string>();
  return out.filter((m) => {
    const key = JSON.stringify(m);
    if (seen.has(key)) return false;
    seen.add(key);
    return true;
  });
}
