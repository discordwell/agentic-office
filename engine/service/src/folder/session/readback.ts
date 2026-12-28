// The read-back: the new draft rendered as a folder must read as what the agent wrote, line for line, in anchors,
// kinds, text, atoms and the marks of words the agent kept. What the core computes is left out: ⟨…⟩ labels and a table
// head's counts, which change as items and rows come and go; [^n] numbers, compared by the note each names in its
// notes.md, as the core keys notes by id; and the marks of new words, which become marks_given notes. Look-alike
// characters compare folded, as the save wrote them. A new line, and a moved line, takes the next anchor the core
// minted. A line a decision changed is compared in text alone, the agent's with the decision's text before it and the
// rendering's with its text after (decided.ts). A new note's notes.md line is left out on both sides (restored.ts,
// saved.ts), and its reference compared by its kind. Any other difference is the core's fault.
import type { InlineToken, ProjectedBlock } from "@agentic-office/contracts";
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
  sameLine,
  tagOf,
  withoutFaces,
} from "../docx/diff/index.ts";
import { readsAs, shownFields, TOKEN_SOURCE, tokensMatchText } from "@agentic-office/contracts/marks";
import { joined, keptWith } from "../../core/kept.ts";
import { showsEmpty } from "../docx/diff/empty-line.ts";
import { leaves } from "../docx/diff/leaves.ts";
import { wordless } from "../docx/diff/mark-look.ts";
import { END_LINE } from "../docx/parse/line.ts";
import { baseView, blocksIn, isBody } from "../docx/diff/base.ts";
import { censusOf, markerDefaults } from "../docx/render/census.ts";
import { textOf, type DecidedText } from "./decided.ts";
import { asTurned, keptMarks, linkDiffers, type StyleMarks } from "./kept-marks.ts";
import { coreFault, problem } from "./problems.ts";
import { KIND, readFault } from "./read-faults.ts";
import {
  anchorsFor,
  faultAt,
  fixedDiffers,
  inStoryOrder,
  labelShown,
  noteHeaderGone,
  noteTaken,
  numberDiffers,
  tagRead,
  turnedFree,
  unplaced,
  untagged,
  withObjects,
  type TypedLabels,
} from "./read-lines.ts";

type Lines = ReadonlyMap<string, readonly FolderLine[]>;
type Shown = Exclude<FolderLine, { kind: "attach" }>;
/** What a text is compared by: its notes, and the numbers a save may have made references of. */
interface Notes {
  /** Each note reference's atom, "⟦fn 1⟧", by the anchor of the note it names in a rendering's notes.md. */
  readonly ids: ReadonlyMap<string, AnchorId>;
  /** Words of the line that read as a cross-reference, on either side (SetRef.occurrence). */
  readonly named?: readonly string[];
}

const NOTE = /⟦(fn|en) [^⟧]*⟧/gu;

/** A rendering's notes: notes.md's first line of each note starts with that note's own reference. */
function notesOf(base: FolderBase): Notes["ids"] {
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
  if ((now.get("notes.md") ?? []).length === 0) return [];
  const refs = new Set(
    [...now]
      .filter(([path]) => path !== "notes.md")
      .flatMap(([, lines]) => lines.flatMap((l) => leaves(tokensIn(l))))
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

const REF = /⟦field (?:REF|NOTEREF|(?:SEQ|STYLEREF)(?: [^⟦⟧]*?)?): "[^"⟧]*"⟧/gu;
const REFERENCE = "⟦field REF⟧";

/** A text with these words, outside its tokens, as references. */
function asRefs(text: string, words: readonly string[]): string {
  if (words.length === 0) return text;
  const any = [...words]
    .sort((a, b) => b.length - a.length)
    .map((w) => w.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&"));
  return text.replace(new RegExp(`${TOKEN_SOURCE}|${any.join("|")}`, "gu"), (m) => (m.startsWith("⟦") ? m : REFERENCE));
}

/**
 * A match text as compared: a typed form field as it shows once made; a note reference by the note it names, or by its kind when notes.md lacks it; a REF
 * field and a caption's number without the result, which the core computes after a renumbering (core/ops/refs.ts, captions.ts) and refDiffers compares.
 */
const compared = (text: string, notes: Notes): string =>
  foldMap(
    asRefs(shownFields(text), notes.named ?? [])
      .replace(NOTE, (ref, kind: string) => {
        const id = notes.ids.get(ref);
        return id === undefined ? `⟦${kind}⟧` : `⟦${kind} {${id}}⟧`;
      })
      .replace(REF, REFERENCE)
      // A tab typed as itself in a text's markup reads as the tab it is.
      .replaceAll("\t", "⇥"),
  )
    .folded.replace(/\s+/gu, " ")
    .trim();

/** Such a field's result differs on a line whose block no receipt changed: only the core's refresh may change one. */
function refDiffers(wrote: Shown, now: Shown, refreshed?: ReadonlySet<string>): string | null {
  const refs = (l: Shown): string => [...lineText(l).matchAll(REF)].map((m) => m[0]).join("");
  return refreshed?.has(now.anchor) === true || sameLine(wrote, now) || refs(wrote) === refs(now)
    ? null
    : "a cross-reference or a caption's number";
}
const plain = (tokens: readonly InlineToken[], notes: Notes): string =>
  compared(tokensMatchText(tokens), notes);

/**
 * A row's cells as words, a cell's trailing empty paragraphs out: a last one taken out is emptied. A number typed
 * before a cell paragraph's words is no word on either side: typed, it makes a numbered item (diff/new-cells.ts), and
 * so is a bullet, which makes a bulleted one (diff/cell-turned.ts).
 */
const trimmed = (cell: string): string => cell.replace(/(?: ¶ )+$/u, "");
const untyped = (words: string): string => words.replace(/^(?:[0-9]{1,3}[.)]|[•*]) /u, "");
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
  /** The style the line takes where it has no tag (read-lines.ts untagged). */
  readonly like?: string | null;
  readonly marks: StyleMarks;
  /** The rendered block is an item its style alone numbers: a line naming the style with no marker makes one. */
  readonly listed?: boolean;
}
const OTHER = "other formatting";
const factsIn = (meta: readonly string[]): string => meta.filter((m) => FACTS.has(m)).join("·");
/** The styles a line made a list item takes with no tag of its own, by name in lower case. */
const LIST_STYLES = new Set(["list paragraph", "list bullet", "list number"]);
const itemLevel = (l: BlockShown): number | null =>
  l.marker?.m === "item" ? l.marker.level : null;

/**
 * The agent's tag against the rendering's line: a tag that names the style the block now has reads as written, though
 * the rendering shows a heading style as its "#", a marker's own style as no tag, and a style that numbers its
 * paragraphs, as List Bullet does, as an item.
 */
function tagDiffers(wrote: BlockShown, now: BlockShown, style: Styles): string | null {
  const tag = tagOf(wrote.meta);
  if (tag === null || style.now === null || tag.toLowerCase() !== style.now.toLowerCase()) {
    // A style its marker stopped giving shows as a tag once a save changes which style most of the marker's lines
    // have (render/body.ts markerDefaults): a block that kept its style reads as written. A line made a list item
    // with no tag takes List Paragraph, as Word's list buttons give it (diff/block.ts), or the file's own List Bullet or
    // List Number (core/ops/format.ts newItemStyle), though the document's other items have none; a new one the style
    // of the item it copies (diff/new-item.ts).
    const listed =
      wrote.marker?.m === "item" &&
      (wrote.anchor === "new" || LIST_STYLES.has(style.now?.toLowerCase() ?? ""));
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
  if (wrote.marker === null && style.listed === true) return null;
  return itemLevel(wrote) === itemLevel(now) ? null : KIND;
}

const notesOn = keptWith<boolean>();
/** Whether a line's words are compared as they stand: they name no note and no reference a side reads its own way. */
function namesNoNote(l: Exclude<Shown, { kind: "fixed" }>, { wrote, now }: NoteSides): boolean {
  if ((wrote.named ?? []).length > 0 || (now.named ?? []).length > 0) return false;
  const words = l.kind === "row" ? l.cells : l.text;
  const holds = (ts: readonly InlineToken[]): boolean => ts.some((t) => (t.t === "link" ? holds(t.children) : t.t === "atom" && t.atom === "note_ref"));
  return !notesOn(words, [], () => (l.kind === "row" ? l.cells.flat().some(holds) : holds(l.text)));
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
  // A line that reads as the agent's does, in a style that is as it was, is the agent's line.
  if (wrote.kind !== "fixed" && style.now === style.was && sameLine(wrote, now) && namesNoNote(wrote, notes)) return null;
  if (wrote.kind === "fixed" && now.kind === "fixed") return fixedDiffers(wrote, now, was);
  if (wrote.kind === "row" && now.kind === "row")
    return readsAs(cellsOf(wrote, notes.wrote), cellsOf(now, notes.now))
      ? linkDiffers(wrote.cells.flat(2), now.cells.flat(2))
      : "the row's cells";
  if (wrote.kind !== "block" || now.kind !== "block") return null;
  // Own look words are the format's to check, on either side (looks.ts). A new line takes the look of the block it
  // copies, hand-set formatting too.
  const asked = style.now === style.was ? wrote.meta : turnedFree(wrote, now, was);
  const shown = asTurned(readLook(now.meta, false).meta, style.marks);
  // The words that had a face of their own may be those that the line's new ones took the place of.
  const isLost = !shown.includes(OTHER) && was?.kind === "block" && lineText(was) !== lineText(wrote);
  const own = asTurned(readLook(asked, false).meta, style.marks).filter((m) => !isLost || m !== OTHER);
  const copied = wrote.anchor === "new" && factsIn(own) === "";
  const seen = { ...now, meta: copied ? shown.filter((m) => !FACTS.has(m)) : shown };
  const tag = tagDiffers({ ...wrote, meta: own }, seen, style);
  if (tag !== null) return tag;
  if (!readsAs(plain(wrote.text, notes.wrote), plain(now.text, notes.now))) return "the text";
  const link = linkDiffers(wrote.text, now.text);
  if (link !== null) return link;
  return keptMarks(was?.kind === "block" ? was.text : null, wrote.text, now.text, style.marks);
}

/**
 * A line a decision changed, written as the decision found it or as it leaves it: its marks, kind and tag are the
 * decision's, so only the text is compared; an object's line, whose words the folder does not show, has none.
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
  if (![text.before, text.after].some((t) => compared(t, notes.wrote) === plain(wrote.text, notes.wrote)))
    return "the text before the decision";
  return plain(now.text, notes.now) === compared(text.after, notes.now)
    ? null
    : "the text the decision left";
}

const linesBy = keptWith<ReadonlyMap<string, Shown>>();
/** The lines of a folder's editable files by their anchors. */
const linesOf = (base: FolderBase): ReadonlyMap<string, Shown> =>
  joined([...baseView(base).own.values()].map(({ lines }) =>
    linesBy(lines, [], () => new Map(shown(lines).flatMap((l) => (l.anchor === "new" ? [] : [[l.anchor, l] as const])))),
  ));

/**
 * The files whose lines and blocks the save left the very ones they were, in the rendering as in the agent's folder, and
 * that the compare is told nothing of: none of their lines can differ, nor stand out of place.
 */
function filesAlike(rendered: FolderBase, now: Lines, before: FolderBase | null, o: ReadBack): ReadonlySet<string> {
  const alike = new Set<string>();
  if (before === null) return alike;
  const [had, has] = [baseView(before), baseView(rendered)];
  if ([...had.own.keys()].join("\n") !== [...has.own.keys()].join("\n")) return alike;
  for (const [path, { lines, blocks }] of has.own) {
    const was = had.own.get(path);
    const last = lines.at(-1);
    const ends = last === undefined || last.kind === "attach" || (last.kind === "fixed" && last.raw === END_LINE);
    if (isBody(path) && !ends && was?.lines === lines && was.blocks === blocks && now.get(path) === lines) alike.add(path);
  }
  const told = [...(o.unsaved ?? []), ...(o.numbers?.keys() ?? []), ...(o.lettered?.keys() ?? []), ...(o.typed?.labels.keys() ?? [])];
  for (const at of told) alike.delete(at.slice(0, at.lastIndexOf(":")));
  const others = [...now].flatMap(([path, lines]) => (alike.has(path) ? [] : shown(lines).map((l) => l.anchor)));
  for (const a of [...(o.excused ?? []), ...(o.emptied ?? []), ...(o.decided?.keys() ?? []), ...(o.named?.keys() ?? []), ...others])
    for (const v of [had, has]) alike.delete(v.entries.get(a as AnchorId)?.line.at.file ?? "");
  // A note's mark reads otherwise where its note has another number.
  const [wrote, drawn] = [notesOf(before), notesOf(rendered)];
  if (wrote.size !== drawn.size || [...wrote].some(([mark, a]) => drawn.get(mark) !== a))
    for (const path of alike) if (marksBy(has.own.get(path)?.lines ?? [], [], () => shown(now.get(path)).some((l) => leaves(tokensIn(l)).some((t) => t.t === "atom" && t.atom === "note_ref")))) alike.delete(path);
  return alike;
}
const marksBy = keptWith<boolean>();

const headsBy = keptWith<readonly ProjectedBlock[]>();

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
  /** The words of a line that set_ref may have made references of (SetRef.occurrence), by the line's anchor. */
  readonly named?: ReadonlyMap<string, readonly string[]>;
  /** Gets a look_taken note for each new line that shows look words it did not write (noteTaken). */
  readonly taken?: FolderNote[];
  /** The clause number typed on each line an outline numbered, by "file:line" (diff/outline.ts). */
  readonly numbers?: ReadonlyMap<string, string>;
  /** The lines numbered by hand between a list's items, by "file:line": each has its item's style (diff/lettered.ts). */
  readonly lettered?: ReadonlyMap<string, unknown>;
  /** Gets the label each saved line shows whose own the save took off its words (read-lines.ts labelShown). */
  readonly typed?: TypedLabels;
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
  const alike = filesAlike(rendered, now, before, o);
  if (alike.size > 0) {
    const [taken, labels]: [FolderNote[], TypedLabels["now"]] = [[], new Map()];
    const told = { ...o, taken, ...(o.typed === undefined ? {} : { typed: { ...o.typed, now: labels } }) };
    if (readsAlike(rendered, now, minted, before, told, alike).length === 0) {
      o.taken?.push(...taken);
      for (const [at, label] of labels) o.typed?.now.set(at, label);
      return [];
    }
  }
  // A fault is told as every line stands.
  return readsAlike(rendered, now, minted, before, o, new Set());
}

/** The same, passing over the files `alike`. */
function readsAlike(
  rendered: FolderBase,
  now: Lines,
  minted: readonly AnchorId[],
  before: FolderBase | null,
  o: ReadBack,
  alike: ReadonlySet<string>,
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
  const each = rendered.files.flatMap((f) => (f.editable ? [{ path: f.path, lines: shown(readFolderFile(f, f.text).lines) }] : []));
  const drawn = each.flatMap((f) => f.lines);
  // The empty paragraph the core puts beside a new table that touched a table (a tracked one deleted is not drawn),
  // which Word needs and no line writes: its anchor is no line's.
  const made = new Set<string>(minted);
  const table = (l: Shown | undefined): boolean =>
    l !== undefined && (l.kind === "row" || (l.kind === "fixed" && l.raw.startsWith("⟦table")));
  // And the one it puts at the body's end where the table that ended the body went (core/ops/table-drops.ts).
  const last = (l: Shown | undefined): boolean =>
    l === undefined || (l.kind === "fixed" && l.raw === END_LINE);
  const gap = (l: Shown, i: number): boolean =>
    l.kind === "block" &&
    l.text.length === 0 &&
    isNew(l.anchor) &&
    !made.has(l.anchor) &&
    (table(drawn[i - 1]) || table(drawn[i + 1]) || last(drawn[i + 1]));
  // A header or footer the file held on no page, which a section draws now that a decision gave it its first page back.
  const drawnAgain = (l: Shown): boolean =>
    isNew(l.anchor) && !made.has(l.anchor) && /^(?:hdr|ftr)/u.test(rendered.blocks.get(l.anchor as AnchorId)?.block.scope ?? "");
  /** The rendering's lines that are compared, and the place of each among all it keeps. */
  const lines: Shown[] = [];
  const places: number[] = [];
  const all: Shown[] = [];
  let first = 0;
  for (const f of each) {
    if (alike.has(f.path)) for (const l of f.lines) all.push(l);
    else
      f.lines.forEach((l, k) => {
        if (!kept(l) || emptied.has(l.anchor) || gap(l, first + k) || drawnAgain(l)) return;
        places.push(all.length);
        lines.push(l);
        all.push(l);
      });
    first += f.lines.length;
  }
  const order = (before ?? rendered).files.filter((f) => f.editable).map((f) => f.path);
  const lined = new Set(each.flatMap((f) => (alike.has(f.path) ? [] : f.lines.map((l) => l.anchor))));
  const left = new Set([...unsaved, ...notesGone(now, lined)]);
  // A header or footer of a first or even page that a decision leaves no section to draw keeps its words, on no line.
  const heads = (before === null ? [] : blocksIn(before)).flatMap((part) => headsBy(part, [], () => part.filter((b) => /^(?:hdr|ftr)/u.test(b.scope))));
  const drawnHeads = new Set(heads.flatMap((b) => (lined.has(b.anchor) ? [b.scope] : [])));
  const undrawnHeads = new Set(heads.flatMap((b) => (drawnHeads.has(b.scope) ? [] : [b.anchor as string])));
  const undrawn = (l: Shown): boolean => undrawnHeads.has(l.anchor);
  // An empty line of the agent's between two tables' lines with no look of its own writes no block: it parts them.
  const parting = (l: Shown, prev: Shown | undefined, next: Shown | undefined): boolean =>
    l.kind === "block" &&
    l.anchor === "new" &&
    l.marker === null &&
    wordless(l) &&
    table(prev) &&
    table(next) &&
    !showsEmpty(l, true);
  const typed = [...order, ...[...now.keys()].filter((p) => !order.includes(p))].flatMap((p) =>
    alike.has(p) || rendered.files.some((f) => f.path === p && !f.editable)
      ? []
      : shown(now.get(p)).filter(
          (l, i, all) =>
            kept(l) &&
            !undrawn(l) &&
            !left.has(`${l.at.file}:${l.at.line}`) &&
            !parting(l, all[i - 1], all[i + 1]),
        ),
  );
  const wasBy = before === null ? new Map<string, Shown>() : linesOf(before);
  const { wrote, expected } = withObjects(
    inStoryOrder(typed, anchorsFor(typed, new Set(lines.map((l) => l.anchor)), [...minted]), lines),
    rendered.standsOn,
  );
  // A note new with this save is compared by its kind, as the agent's [^N] for it names no note of the base.
  const ids = {
    wrote: notesOf(before ?? rendered),
    now: new Map([...notesOf(rendered)].filter(([, a]) => !isNew(a))),
  };
  const styleIn = (base: FolderBase | null, l: Shown): string | null => {
    const b = base?.blocks.get(l.anchor as AnchorId)?.block;
    return b !== undefined && "style" in b ? b.style : null;
  };
  const marksIn = (base: FolderBase | null, l: Shown) => base?.styleMarks?.get(l.anchor as AnchorId) ?? [];
  const styleOf = (l: Shown): Styles => {
    const [now, was] = [styleIn(rendered, l), styleIn(before, l)];
    return {
      now,
      was,
      marks: { before: now === was ? marksIn(before, l) : null, now: marksIn(rendered, l) },
      listed: rendered.styleListed?.has(l.anchor as AnchorId) === true,
    };
  };
  /** The mark a note's line shows before its words where the file's paragraph has none. */
  const opens = (base: FolderBase, l: Shown): string => {
    const b = base.blocks.get(l.anchor as AnchorId)?.block;
    return b !== undefined && "text" in b && b.opens !== undefined ? b.opens : "";
  };
  const plainStyles = markerDefaults(censusOf(before === null ? [] : blocksIn(before)));
  const problems: FolderProblem[] = [];
  for (let i = 0; i < Math.max(wrote.length, lines.length); i++) {
    const [a, r] = [wrote[i], lines[i]];
    const at = faultAt(a, r, o.blame);
    if (a === undefined || r === undefined || expected[i] !== r.anchor) {
      const what = r === undefined ? "a line the document lacks" : `{${r.anchor}} out of place`;
      problems.push(coreFault(at, `readback: ${what}`, a === undefined ? null : lineText(a)));
      break;
    }
    const named = o.named?.get(r.anchor) ?? [];
    const notes = { wrote: { ids: ids.wrote, named }, now: { ids: ids.now, named } };
    const text = textOf(
      o.decided,
      a.anchor,
      r.anchor,
      (t) => a.kind === "block" && plain(a.text, notes.wrote) === compared(t, notes.wrote),
    );
    const seen =
      text === undefined
        ? differs(a, r, a.anchor === "new" ? undefined : wasBy.get(a.anchor), notes, {
            ...styleOf(r),
            like: o.lettered?.has(`${a.at.file}:${a.at.line}`)
              ? styleOf(r).now
              : untagged(a, before, plainStyles),
          })
        : decidedDiffers(a, r, { before: `${opens(before ?? rendered, a)}${text.before}`, after: `${opens(rendered, r)}${text.after}` }, notes);
    const d = seen ?? refDiffers(a, r, o.refreshed);
    const number = d === null ? numberDiffers(a, r, o.numbers) : null;
    if (number !== null) problems.push(number);
    if (d !== null)
      problems.push(
        readFault(at, d, a, r, { lines: all, at: places[i] ?? 0, was: wasBy, indents: rendered.listIndents }),
      );
    noteTaken(a, r, o.taken, { lines: all, at: places[i] ?? 0, was: wasBy });
    noteHeaderGone(a, r, o.taken);
    labelShown(a, r, o.typed);
  }
  return problems;
}
