// The read-back: the new draft rendered as a folder must read as what the agent wrote, line for line, in anchors,
// kinds, text, atoms and the marks of words the agent kept. What the core computes is left out: ⟨…⟩ labels and a table
// head's counts, which change as items and rows come and go; [^n] numbers, compared by the note each names in its
// notes.md, as the core keys notes by id; and the marks of new words, which become marks_given notes. Look-alike
// characters compare folded, as the save wrote them. A new line, and a moved line, takes the next anchor the core
// minted. A line a decision changed is compared in text alone, the agent's with the decision's text before it and the
// rendering's with its text after (decided.ts). A new note's notes.md line is left out on both sides (restored.ts,
// saved.ts), and its reference compared by its kind. Any other difference is the core's fault.
import type { InlineToken, Mark } from "@agentic-office/contracts";
import { foldMap } from "@agentic-office/contracts/fold";
import type {
  FolderBase,
  FolderLine,
  FolderNote,
  FolderProblem,
  LineAt,
} from "@agentic-office/contracts/folder";
import type { AnchorId } from "@agentic-office/types";
import {
  FACTS,
  lineText,
  readFolderFile,
  readLook,
  tagOf,
  withoutFaces,
} from "../docx/diff/index.ts";
import { tokensMatchText } from "@agentic-office/contracts/marks";
import { END_LINE } from "../docx/parse/line.ts";
import { clauseNumber } from "../../core/styles/typed-numbers.ts";
import type { DecidedText } from "./decided.ts";
import { coreFault, problem } from "./problems.ts";
import { KIND, readFault } from "./read-faults.ts";
import {
  anchorsFor,
  faultAt,
  fixedDiffers,
  inStoryOrder,
  likeStyle,
  noteTaken,
  tagRead,
  unplaced,
} from "./read-lines.ts";

type Lines = ReadonlyMap<string, readonly FolderLine[]>;
type Shown = Exclude<FolderLine, { kind: "attach" }>;
/** Each note reference's atom, "⟦fn 1⟧", by the anchor of the note it names in a rendering's notes.md. */
type Notes = ReadonlyMap<string, AnchorId>;

const NOTE = /⟦(fn|en) [^⟧]*⟧/gu;

/** A rendering's notes: notes.md's first line of each note starts with that note's own reference. */
function notesOf(base: FolderBase): Notes {
  const file = base.files.find((f) => f.path === "notes.md");
  const out = new Map<string, AnchorId>();
  for (const l of file === undefined ? [] : readFolderFile(file, file.text).lines) {
    const own = l.kind === "block" ? l.text[0] : undefined;
    if (l.kind === "block" && own?.t === "atom" && own.atom === "note_ref" && l.anchor !== "new")
      out.set(own.token, l.anchor);
  }
  return out;
}

const shown = (lines: readonly FolderLine[] | undefined): Shown[] =>
  (lines ?? []).filter((l): l is Shown => l.kind !== "attach");

/** A line's tokens: a block's text, or every paragraph of a row's cells. */
const tokensIn = (l: FolderLine): readonly InlineToken[] =>
  l.kind === "block" ? l.text : l.kind === "row" ? l.cells.flat(2) : [];

/**
 * The agent's notes.md lines, as "file:line", of each note whose reference no other line holds and that the rendering
 * lacks: the save deleted it with the line that held its reference (core/ops/content.ts), so they are left out.
 */
function notesGone(now: Lines, drawn: ReadonlySet<string>): string[] {
  const refs = new Set(
    [...now]
      .filter(([path]) => path !== "notes.md")
      .flatMap(([, lines]) => lines.flatMap((l) => tokensIn(l)))
      .flatMap((t) => (t.t === "atom" && t.atom === "note_ref" ? [t.token] : [])),
  );
  let note = "";
  return shown(now.get("notes.md")).flatMap((l) => {
    const own = tokensIn(l)[0];
    if (own?.t === "atom" && own.atom === "note_ref") note = own.token;
    const gone = l.anchor !== "new" && !drawn.has(l.anchor) && note !== "" && !refs.has(note);
    return gone ? [`${l.at.file}:${l.at.line}`] : [];
  });
}

const REF = /⟦field REF: "[^"⟧]*"⟧/gu;

/**
 * A match text as compared: a note reference by the note it names, or by its kind when notes.md lacks it; a REF
 * field without its result, which the core computes after a renumbering (core/ops/refs.ts) and refDiffers compares.
 */
const compared = (text: string, notes: Notes): string =>
  foldMap(
    text
      .replace(NOTE, (ref, kind: string) => {
        const id = notes.get(ref);
        return id === undefined ? `⟦${kind}⟧` : `⟦${kind} {${id}}⟧`;
      })
      .replace(REF, "⟦field REF⟧"),
  )
    .folded.replace(/\s+/gu, " ")
    .trim();

/** A REF field's result differs on a line whose block no receipt changed: only the core's refresh may change one. */
function refDiffers(wrote: Shown, now: Shown, refreshed?: ReadonlySet<string>): string | null {
  const refs = (l: Shown): string => [...lineText(l).matchAll(REF)].map((m) => m[0]).join("");
  return refreshed?.has(now.anchor) === true || refs(wrote) === refs(now)
    ? null
    : "a cross-reference";
}
const plain = (tokens: readonly InlineToken[], notes: Notes): string =>
  compared(tokensMatchText(tokens), notes);

interface Word {
  readonly text: string;
  readonly marks: string;
}

/** A text's words, each with the marks of its characters. */
function wordsOf(tokens: readonly InlineToken[], outer: readonly Mark[] = []): Word[] {
  const out: Word[] = [];
  let text = "";
  let marks = "";
  const flush = (): void => {
    if (text !== "") out.push({ text: foldMap(text).folded, marks });
    [text, marks] = ["", ""];
  };
  for (const t of tokens) {
    if (t.t === "link") {
      flush();
      out.push(...wordsOf(t.children, outer));
      continue;
    }
    if (t.t !== "text") {
      flush();
      continue;
    }
    for (const ch of t.text) {
      if (/\s/u.test(ch)) {
        flush();
        continue;
      }
      text += ch;
      marks = [...new Set([...outer, ...t.marks])].sort().join(",");
    }
  }
  flush();
  return out;
}

/** The lengths of the longest common runs of a[i..] and b[j..], by word text. */
function lcsTable(a: readonly Word[], b: readonly Word[]): (i: number, j: number) => number {
  const t: number[][] = Array.from({ length: a.length + 1 }, () =>
    Array.from({ length: b.length + 1 }, () => 0),
  );
  const at = (i: number, j: number): number => t[i]?.[j] ?? 0;
  for (let i = a.length - 1; i >= 0; i--)
    for (let j = b.length - 1; j >= 0; j--) {
      const same = a[i]?.text === b[j]?.text;
      (t[i] as number[])[j] = same ? at(i + 1, j + 1) + 1 : Math.max(at(i + 1, j), at(i, j + 1));
    }
  return at;
}

/** The pairs of an LCS of two word lists by text, as index pairs. */
function lcs(a: readonly Word[], b: readonly Word[]): [number, number][] {
  const at = lcsTable(a, b);
  const pairs: [number, number][] = [];
  for (let i = 0, j = 0; i < a.length && j < b.length;) {
    if (a[i]?.text === b[j]?.text) pairs.push([i++, j++]);
    else if (at(i + 1, j) >= at(i, j + 1)) i++;
    else j++;
  }
  return pairs;
}

/**
 * The marks of each word the agent kept from the base, against the rendering: the first that differs, or null. A mark
 * the line's style gives once saved (`given`) is not printed, so it is left out on both sides: a style the save first
 * gives a look may give a mark the words kept by hand.
 */
function keptMarks(
  was: readonly InlineToken[] | null,
  wrote: readonly InlineToken[],
  now: readonly InlineToken[],
  given: readonly Mark[],
): string | null {
  if (was === null) return null;
  const [w, a, r] = [wordsOf(was), wordsOf(wrote), wordsOf(now)];
  const kept = new Set(lcs(w, a).flatMap(([i, j]) => (w[i]?.marks === a[j]?.marks ? [j] : [])));
  const own = (x: Word | undefined): string =>
    (x?.marks ?? "")
      .split(",")
      .filter((m) => !given.includes(m as Mark))
      .join(",");
  for (const [j, k] of lcs(a, r))
    if (kept.has(j) && own(a[j]) !== own(r[k])) return `the marks of "${a[j]?.text ?? ""}"`;
  return null;
}

/**
 * A row's cells as words, a cell's trailing empty paragraphs out: a last one taken out is emptied. A number typed
 * before a cell paragraph's words is no word on either side: typed, it makes a numbered item (diff/new-cells.ts).
 */
const trimmed = (cell: string): string => cell.replace(/(?: ¶ )+$/u, "");
const untyped = (words: string): string => words.replace(/^[0-9]{1,3}[.)] /u, "");
const cellsOf = (l: Extract<FolderLine, { kind: "row" }>, notes: Notes): string =>
  l.cells.map((c) => trimmed(c.map((p) => untyped(plain(p, notes))).join(" ¶ "))).join(" | ");

/** The notes each side's references name: the agent's in the base it wrote against, the rendering's in its own. */
interface NoteSides {
  readonly wrote: Notes;
  readonly now: Notes;
}

type BlockShown = Extract<Shown, { kind: "block" }>;
/** A rendered block's style, and the style its block had in the base the agent wrote against. */
interface Styles {
  readonly now: string | null;
  readonly was: string | null;
  /** A new line's: the style of the line its [like {anchor}] names, which it takes (read-lines.ts). */
  readonly like?: string | null;
  /** The rendered block's style's own marks. */
  readonly marks?: readonly Mark[];
}
const factsIn = (meta: readonly string[]): string => meta.filter((m) => FACTS.has(m)).join("·");
/** The styles a line made a list item takes with no tag of its own, by name in lower case. */
const LIST_STYLES = new Set(["list paragraph", "list bullet", "list number"]);
const itemLevel = (l: BlockShown): number | null =>
  l.marker?.m === "item" ? l.marker.level : null;

/**
 * The agent's tag against the rendering's line: a tag that names the style the block now has reads as written, though
 * the rendering shows a heading style as its "#" and a marker's own style as no tag.
 */
function tagDiffers(wrote: BlockShown, now: BlockShown, style: Styles): string | null {
  const tag = tagOf(wrote.meta);
  if (tag === null || style.now === null || tag.toLowerCase() !== style.now.toLowerCase()) {
    // A style its marker stopped giving shows as a tag once a save changes which style most of the marker's lines
    // have (render/body.ts markerDefaults): a block that kept its style reads as written. A line made a list item
    // with no tag takes List Paragraph, as Word's list buttons give it (diff/block.ts), or the file's own List Bullet or
    // List Number (core/ops/format.ts newItemStyle), though the document's other items have none.
    const listed = wrote.marker?.m === "item" && LIST_STYLES.has(style.now?.toLowerCase() ?? "");
    const same =
      tag === null &&
      style.now !== null &&
      (style.now === style.was || style.now === style.like || listed);
    const shown = unplaced(withoutFaces(now.meta)).filter((m) => !same || m !== style.now);
    // A face the line names may be its style's, which the rendering then leaves out: faces are the formats' to check.
    const written = unplaced(withoutFaces(wrote.meta));
    if (written.join("·") !== shown.join("·")) return tagRead(shown, written);
    return JSON.stringify(wrote.marker) === JSON.stringify(now.marker) ? null : KIND;
  }
  if (factsIn(wrote.meta) !== factsIn(now.meta))
    return tagRead(
      now.meta.filter((m) => FACTS.has(m)),
      wrote.meta.filter((m) => FACTS.has(m)),
    );
  return itemLevel(wrote) === itemLevel(now) ? null : KIND;
}

/** What differs between the agent's line and the rendering's, or null. `style`: the block's style, now and before. */
function differs(
  wrote: Shown,
  now: Shown,
  was: Shown | undefined,
  notes: NoteSides,
  style: Styles,
): string | null {
  if (wrote.kind !== now.kind)
    return `a ${now.kind} line where the folder has a ${wrote.kind} line`;
  if (wrote.kind === "fixed" && now.kind === "fixed") return fixedDiffers(wrote, now);
  if (wrote.kind === "row" && now.kind === "row")
    return cellsOf(wrote, notes.wrote) === cellsOf(now, notes.now) ? null : "the row's cells";
  if (wrote.kind !== "block" || now.kind !== "block") return null;
  // Own look words are the format's to check, on either side (looks.ts). A new line takes the look of the block it
  // copies, hand-set formatting too.
  const own = readLook(wrote.meta, false).meta;
  const shown = readLook(now.meta, false).meta;
  const copied = wrote.anchor === "new" && factsIn(own) === "";
  const seen = { ...now, meta: copied ? shown.filter((m) => !FACTS.has(m)) : shown };
  const tag = tagDiffers({ ...wrote, meta: own }, seen, style);
  if (tag !== null) return tag;
  if (plain(wrote.text, notes.wrote) !== plain(now.text, notes.now)) return "the text";
  return keptMarks(
    was?.kind === "block" ? was.text : null,
    wrote.text,
    now.text,
    style.marks ?? [],
  );
}

/**
 * A line a decision changed: its marks, kind and tag are the decision's, so only the text is compared; an object's
 * line, whose words the folder does not show, has none to compare.
 */
function decidedDiffers(
  wrote: Shown,
  now: Shown,
  text: DecidedText,
  notes: NoteSides,
): string | null {
  if (wrote.kind !== now.kind)
    return `a ${now.kind} line where the folder has a ${wrote.kind} line`;
  if (wrote.kind !== "block" || now.kind !== "block") return null;
  if (plain(wrote.text, notes.wrote) !== compared(text.before, notes.now))
    return "the text before the decision";
  return plain(now.text, notes.now) === compared(text.after, notes.now)
    ? null
    : "the text the decision left";
}

/** The rendering's editable lines in file order, parsed as the save parses the agent's. */
function linesOf(base: FolderBase): Shown[] {
  return base.files.flatMap((f) => (f.editable ? shown(readFolderFile(f, f.text).lines) : []));
}

export interface ReadBack {
  /** The lines of the blocks a person changed since the save applied, or that a decision added or took out: left out
   * on both sides, since levelling and the decision answer for them. */
  readonly excused?: ReadonlySet<string>;
  /** Each line a decision changed, by its anchor. */
  readonly decided?: ReadonlyMap<string, DecidedText>;
  /** The line of the agent's change that reached a block, by the block's line anchor: where a fault is told. A fault
   * no change reached is the save's, on no line. Without it a fault is told on the line that differs. */
  readonly blame?: (anchor: string) => LineAt | null;
  /** The agent's lines a partial save did not write, by "file:line": left out of the agent's side. */
  readonly unsaved?: ReadonlySet<string>;
  /** The paragraphs a deletion emptied, since the body ends with one (the core's paragraph_emptied note): the agent
   * took their lines out, so the rendering's empty line is left out and a line moved from there takes a minted anchor. */
  readonly emptied?: ReadonlySet<string>;
  /** The lines of the blocks the save's receipts changed, whose REF fields the core may have refreshed. */
  readonly refreshed?: ReadonlySet<string>;
  /** Gets a look_taken note for each new line that shows look words it did not write (noteTaken). */
  readonly taken?: FolderNote[];
  /** The clause number typed on each line an outline numbered, by "file:line" (diff/outline.ts). */
  readonly numbers?: ReadonlyMap<string, string>;
}

/**
 * A clause number typed on a line an outline numbered that the saved file numbers otherwise, as a list's level whose
 * form the document keeps, or a new heading's number the save gives: the line, with the number to write.
 */
function numberDiffers(
  a: Shown,
  r: Shown,
  numbers: ReadonlyMap<string, string> | undefined,
): FolderProblem | null {
  const typed = numbers?.get(`${a.at.file}:${a.at.line}`);
  if (typed === undefined || r.kind !== "block" || r.label === null) return null;
  const [t, s] = [clauseNumber(typed), clauseNumber(r.label)];
  if (t !== null && s !== null && t.prefix === s.prefix && t.parts.join() === s.parts.join())
    return null;
  return problem(
    "not_expressible",
    a.at,
    `${typed} would read ⟨${r.label}⟩ once saved, as the list it joins numbers it there: write ${r.label} in its place.`,
    { wrote: lineText(a) },
  );
}

/**
 * Empty: the rendering reads as the agent's folder. `now` holds the agent's lines, a restored anchor put back. A line
 * with no anchor, one whose block the save deleted (a move) and an anchor's second line take the next minted anchor.
 * `before` is the base the save was made against. The files are read as one sequence, so a body split at another
 * place still reads as the same lines.
 */
export function readsAsFolder(
  rendered: FolderBase,
  now: Lines,
  minted: readonly AnchorId[],
  before: FolderBase | null = null,
  o: ReadBack = {},
): readonly FolderProblem[] {
  const excused = o.excused ?? new Set<string>();
  const unsaved = o.unsaved ?? new Set<string>();
  // A new table's head line is computed: its counts and look are the core's, and the agent writes only its rows.
  const isNew = (a: string): boolean => before !== null && !before.blocks.has(a as AnchorId);
  // The body's last line holds no block: its page setup is the set_section's to check.
  const kept = (l: Shown): boolean =>
    !excused.has(l.anchor) &&
    !(l.kind === "fixed" && l.raw.startsWith("⟦table") && isNew(l.anchor)) &&
    !(l.kind === "fixed" && l.raw === END_LINE);
  const emptied = o.emptied ?? new Set<string>();
  const drawn = linesOf(rendered);
  // The empty paragraph the core puts beside a new table that touched a table (a tracked one deleted is not drawn),
  // which Word needs and no line writes.
  const table = (l: Shown | undefined): boolean =>
    l !== undefined && (l.kind === "row" || (l.kind === "fixed" && l.raw.startsWith("⟦table")));
  const gap = (l: Shown, i: number): boolean =>
    l.kind === "block" &&
    l.text.length === 0 &&
    isNew(l.anchor) &&
    (table(drawn[i - 1]) || table(drawn[i + 1]));
  const lines = drawn.filter((l, i) => kept(l) && !emptied.has(l.anchor) && !gap(l, i));
  const order = (before ?? rendered).files.filter((f) => f.editable).map((f) => f.path);
  const left = new Set([...unsaved, ...notesGone(now, new Set(drawn.map((l) => l.anchor)))]);
  // An empty line of the agent's between two tables' lines writes no block: it parts them (diff/apart.ts).
  const parting = (l: Shown, prev: Shown | undefined, next: Shown | undefined): boolean =>
    l.kind === "block" &&
    l.anchor === "new" &&
    l.marker === null &&
    l.text.every((t) => t.t === "text" && t.text.trim() === "") &&
    table(prev) &&
    table(next);
  const typed = [...order, ...[...now.keys()].filter((p) => !order.includes(p))].flatMap((p) =>
    rendered.files.some((f) => f.path === p && !f.editable)
      ? []
      : shown(now.get(p)).filter(
          (l, i, all) =>
            kept(l) &&
            !left.has(`${l.at.file}:${l.at.line}`) &&
            !parting(l, all[i - 1], all[i + 1]),
        ),
  );
  const wasBy = new Map(
    (before === null ? [] : linesOf(before)).map((l) => [l.anchor, l] as const),
  );
  const { wrote, expected } = inStoryOrder(
    typed,
    anchorsFor(typed, new Set(lines.map((l) => l.anchor)), [...minted]),
    lines,
  );
  // A note new with this save is compared by its kind, as the agent's [^N] for it names no note of the base.
  const notes = {
    wrote: notesOf(before ?? rendered),
    now: new Map([...notesOf(rendered)].filter(([, a]) => !isNew(a))),
  };
  const styleIn = (base: FolderBase | null, l: Shown): string | null => {
    const b = base?.blocks.get(l.anchor as AnchorId)?.block;
    return b !== undefined && "style" in b ? b.style : null;
  };
  const styleOf = (l: Shown): Styles => ({
    now: styleIn(rendered, l),
    was: styleIn(before, l),
    marks: rendered.styleMarks?.get(l.anchor as AnchorId) ?? [],
  });
  const problems: FolderProblem[] = [];
  for (let i = 0; i < Math.max(wrote.length, lines.length); i++) {
    const [a, r] = [wrote[i], lines[i]];
    const at = faultAt(a, r, o.blame);
    if (a === undefined || r === undefined || expected[i] !== r.anchor) {
      const what = r === undefined ? "a line the document lacks" : `{${r.anchor}} out of place`;
      problems.push(coreFault(at, `readback: ${what}`, a === undefined ? null : lineText(a)));
      break;
    }
    const text = o.decided?.get(r.anchor);
    const seen =
      text === undefined
        ? differs(a, r, a.anchor === "new" ? undefined : wasBy.get(a.anchor), notes, {
            ...styleOf(r),
            like: likeStyle(a, before),
          })
        : decidedDiffers(a, r, text, notes);
    const d = seen ?? refDiffers(a, r, o.refreshed);
    const number = d === null ? numberDiffers(a, r, o.numbers) : null;
    if (number !== null) problems.push(number);
    if (d !== null)
      problems.push(
        readFault(at, d, a, r, { lines, at: i, was: wasBy, indents: rendered.listIndents }),
      );
    noteTaken(a, r, o.taken);
  }
  return problems;
}
