// Edits as the folder's files with them made. The deck stands as a file of lines for each slide; an edit puts other words
// or facts on a line, lines after it, takes a block out or somewhere else, or brings a slide like another one. What a
// text leaves out of a box's place and looks stays as it is. Each line of the files keeps the edit it comes from, since a
// save answers by line.
import { kindOf } from "@agentic-office/deck/facts";
import { matchText } from "@agentic-office/contracts/marks";
import type { DeckBase } from "@agentic-office/deck/folder";
import type { DeckCommentOp } from "@agentic-office/service/core/deck-comments";
import {
  holdsBox,
  isShapeName,
  newKind,
  oneLine,
  pieceHeadOf,
  wordsAt,
} from "@agentic-office/service/ao/deck";
import type { Box, Refusal } from "../types.ts";
import { paired } from "./align.ts";
import { byWords, isByWords } from "./by-words.ts";
import { between, cellWords, fitRow, isRow, setCell, setColumn, setRow } from "./cells.ts";
import { lineAs, unnamed, Unmade, wrote, type Claim, type Entry, type Step } from "./entries.ts";
import { figuresPut } from "./figures.ts";
import { plain, reworded } from "./reworded.ts";
import { wordsRead, type Laid } from "./lines.ts";
import type { SlideKey } from "@agentic-office/types";
import { MASTER_MD, withMasterWords } from "./masters.ts";
import type { LaidDeck } from "./open.ts";
import type { DeckEdit, DeckMasterLine } from "./types.ts";

export type Numbered = readonly (readonly [number, DeckEdit])[];

interface Sheet {
  file: string;
  /** The slide whose file it is; null for a new one. */
  readonly slide: string | null;
  readonly entries: Entry[];
  edit?: number;
}

export interface CommentAsk {
  readonly edit: number;
  readonly op: DeckCommentOp;
}

export interface Written {
  readonly files: ReadonlyMap<string, string>;
  /** The edits each line of a file comes from, in their order. */
  readonly from: ReadonlyMap<string, readonly (readonly number[])[]>;
  /** Those that wrote on a line of the file given, by its name. */
  readonly on: ReadonlyMap<string, readonly number[]>;
  /** Those that wrote on a box or on what stands under it, by the box's name. */
  readonly within: ReadonlyMap<string, readonly number[]>;
  readonly refused: readonly Refusal[];
  /** The pictures the edits bring, by the names their lines give them. */
  readonly pictures: ReadonlyMap<string, Uint8Array>;
  /** The edit that brought a slide's file, or moved it. */
  sheetEdit(file: string): number | undefined;
  /** The lines of the file given that an edit takes out. */
  readonly gone: ReadonlyMap<Laid, number>;
  /** The line of the file given that an edit names. */
  readonly named: ReadonlyMap<number, Laid>;
  /** The edits that put a line elsewhere. */
  readonly moves: ReadonlySet<number>;
  /** What is asked of what stands on many slides, with what a change of it says that it was. */
  readonly onMasters: readonly { readonly edit: number; readonly kind: "text" | "place" | "removed"; readonly said: string }[];
  /** Several edits by words of one line, by the first of them, which wrote it. */
  readonly together: ReadonlyMap<number, readonly number[]>;
  /** The edits that changed a line, or something no line holds: of any other there is nothing to tell. */
  readonly did: ReadonlySet<number>;
  /** The edit that has each part of the file that one asks for: "e47mb8:words", "e47mb8:place", "ktsb0p:cell". */
  readonly claims: ReadonlyMap<string, number>;
  /** The columns that edits put in, by the texts of their cells. */
  readonly columns: readonly { readonly edit: number; readonly values: readonly string[] }[];
  /** Charts that take their figures from a workbook handed in. */
  readonly workbooks: readonly { readonly edit: number; readonly line: Laid; readonly bytes: Uint8Array }[];
  /** Other words for the shapes of diagrams. */
  readonly diagrams: readonly { readonly edit: number; readonly line: Laid; readonly text: string }[];
  /** What is asked of the deck's comments, in its order. */
  readonly comments: readonly CommentAsk[];
}

const indentOf = (text: string): number => text.length - text.trimStart().length;
const inch = (points: number): string => String(Math.round((points / 72) * 1e4) / 1e4);
/** A name in braces at a line's start, which a line of the folder has and one of `read` has not. */
const NAMED = /^\s*#?\s*\{([0-9a-z]{6})\}/u;
const SLIDE = /^#\s*slide\b/iu;

/** The first line of a new box as the folder reads one: a form with a place, or one that needs none. */
function startsBox(text: string): boolean {
  if (indentOf(text) > 0 || isRow(text)) return false;
  if (holdsBox(text)) return true;
  const label = pieceHeadOf(text).label.split(" · ")[0] ?? "";
  const kind = newKind(label);
  return (kind !== null && kind !== "placeholder") || isShapeName(label);
}

/** A box's line of its own with the place, facts and words that `typed` leaves out as `was` has them. */
export function filledIn(was: string, typed: string): string {
  const [old, head] = [pieceHeadOf(was), pieceHeadOf(typed)];
  // Without its place a line does not say where what the box is ends: `content · table 10 × 3 · text 12 pt`.
  const more = old.label.split(" · ").slice(1);
  const now = { ...head, facts: head.facts.filter((f) => !more.includes(f)) };
  const isNamed = now.label !== "" && (now.label === old.label || old.label.startsWith(`${now.label} · `));
  if (!isNamed)
    throw new Unmade("text_unread", `A box's line begins with what the box is, here \`${old.label}\`: write the line as \`read\` gives it, or give \`words\` in place of \`text\` to change its words alone.`);
  const at = /(?:^| · )(x \S+ y \S+ w [\d.]+ h [\d.]+)/u;
  const box = at.exec(typed.slice(0, wordsAt(typed) < 0 ? undefined : wordsAt(typed)))?.[1] ?? at.exec(was)?.[1];
  const kept = old.facts.map((f) => {
    const kind = kindOf(f);
    return kind === null ? f : (now.facts.find((x) => kindOf(x) === kind) ?? f);
  });
  const facts = [...kept, ...now.facts.filter((f) => !kept.includes(f) && (kindOf(f) === null || !old.facts.some((o) => kindOf(o) === kindOf(f))))];
  const words = now.text === null ? wordsOf(was) : wordsOf(typed);
  return `${[old.label, ...(box === undefined ? [] : [box]), ...facts].join(" · ")}${words === null ? "" : `: ${words}`}`;
}

/** The words behind a box's facts, as written; null for a line that holds none. */
function wordsOf(line: string): string | null {
  const at = wordsAt(line);
  if (at >= 0) return line.slice(at + 2);
  return /:\s*$/u.test(line) ? "" : null;
}
/** Its place, as written; "" for a line that says none. */
const PLACE = / · x \S+ y \S+ w [\d.]+ h [\d.]+/u;
const placeOf = (line: string): string => PLACE.exec(line)?.[0] ?? "";
const placeLine = ([x, y, w, h]: Box): string => ` · x ${inch(x)} y ${inch(y)} w ${inch(w)} h ${inch(h)}`;
/** A place given in points. */
function boxIn(given: unknown): Box {
  if (!Array.isArray(given) || given.length !== 4 || !given.every((n) => Number.isFinite(n)) || given[2] < 0 || given[3] < 0) throw new Unmade("edit_unread", "`box` is [x, y, width, height] in points.");
  return given as unknown as Box;
}
const SECTION = / · section "(?:[^"\\]|\\.)*"/u;
/** A box's line with other words, or none. */
const withWords = (line: string, words: string | null): string => {
  const at = wordsAt(line);
  const head = at >= 0 ? line.slice(0, at) : line.replace(/:\s*$/u, "");
  return words === null ? head : `${head}: ${words}`;
};

const KINDS: readonly (readonly [readonly [number, number, number, number?], string])[] = [
  [[0x89, 0x50, 0x4e, 0x47], "png"],
  [[0xff, 0xd8, 0xff], "jpg"],
  [[0x47, 0x49, 0x46], "gif"],
  [[0x49, 0x49, 0x2a], "tiff"],
  [[0x4d, 0x4d, 0x00], "tiff"],
];
function extensionOf(bytes: Uint8Array): string {
  const hit = KINDS.find(([head]) => head.every((b, i) => bytes[i] === b));
  if (hit !== undefined) return hit[1];
  if (/^\s*(?:<\?xml[^>]*>\s*)?(?:<!--[\s\S]*?-->\s*)*<svg\b/u.test(new TextDecoder().decode(bytes.subarray(0, 2000)))) return "svg";
  throw new Unmade("picture_unread", "The bytes are no picture that a deck shows: give a PNG, a JPEG, a GIF, a TIFF or an SVG.");
}

export function written(base: DeckBase, { lines, masters }: Pick<LaidDeck, "lines" | "masters">, edits: Numbered): Written {
  const refused: Refusal[] = [];
  const pictures = new Map<string, Uint8Array>();
  const byName = new Map(lines.map((l) => [l.line, l] as const));
  const cellRows = new Map(lines.flatMap((l) => (l.cells ?? []).map((c) => [c.cell, l] as const)));
  const at = new Map(lines.map((l) => [`${l.file}:${l.at}`, l] as const));
  const named = new Map<number, Laid>();
  const taken = new Map<string, Step>();
  const gone = new Map<Laid, number>();
  const moves = new Map<Step, Laid>();
  const columns = new Set<Step>();
  const added: { readonly edit: number; readonly values: readonly string[] }[] = [];
  const comments: CommentAsk[] = [];
  const workbooks: { readonly edit: number; readonly line: Laid; readonly bytes: Uint8Array }[] = [];
  const diagrams: { readonly edit: number; readonly line: Laid; readonly text: string }[] = [];
  /** The lines whose comments an edit asks something of; `isNew`: it puts one there. */
  const remarked: { readonly on: Laid; readonly isNew: boolean; readonly edit: number }[] = [];
  const threads = new Map(lines.flatMap((l) => (l.comments ?? []).flatMap((c) => [c.id, ...c.answers.map((a) => a.id)].map((id) => [id, { on: l, thread: c.id }] as const))));
  /** Takes these lines out of a slide, where no other edit writes on them. */
  const drop = (entries: Entry[], from: number, count: number, step: Step): void => {
    const block = entries.slice(from, from + count);
    // A box that went elsewhere with its lines, and a column through all rows, are no edit of one line among them.
    const isOn = (e: Entry, by: Step): boolean => by !== step && by !== step.of && !columns.has(by) && (!moves.has(by) || moves.get(by) === e.laid);
    const other = block.flatMap((e) => (e.by ?? []).filter((by) => isOn(e, by)))[0];
    // A comment stays at the slide where its box goes, so one that stands may be answered in the same call.
    const said = remarked.find((r) => block.some((e) => e.laid === r.on) && (r.isNew || block[0]?.laid?.kind === "slide"));
    if (said !== undefined) throw new Unmade("line_removed", `Edit ${said.edit} asks something of what this one takes out: give one of the two.`);
    if (other !== undefined) throw new Unmade("line_removed", `Edit ${other.edit} writes on what this one takes out: give one of the two.`);
    entries.splice(from, count);
    if (step.of === undefined) for (const e of block) if (e.laid !== undefined) gone.set(e.laid, step.edit);
  };
  let sheets: Sheet[] = base.slides.map((s) => ({
    file: s.file,
    slide: s.anchor,
    entries: (base.files[s.file] ?? "").replace(/\n$/u, "").split("\n").map((text, k) => {
      const laid = at.get(`${s.file}:${k}`);
      return laid === undefined ? { text } : { text, laid };
    }),
  }));

  /** What stands on many slides, on lines of a file of its own; a line that goes is null. */
  const onMasters = (base.files[MASTER_MD] ?? "").split("\n").map((text): { text: string | null; by?: number } => ({ text }));
  const asksOfMasters: { readonly edit: number; readonly kind: "text" | "place" | "removed"; readonly said: string }[] = [];
  const inMaster = (l: DeckMasterLine, given: DeckEdit, step: Step, claim: Claim): void => {
    if (step.of !== undefined) throw new Unmade("place_unfit", "What stands on many slides is no part of a slide like another one: change it by an edit of its own.");
    const k = onMasters.findIndex((x) => x.text?.startsWith(`{${l.line}} `) === true);
    const at = onMasters[k];
    if (at?.text == null) throw new Unmade("line_removed", `Another edit takes the line ${l.line} out.`);
    const put = (text: string): void => void Object.assign(at, { text, by: step.edit });
    if ("remove" in given) {
      if (at.by !== undefined) throw new Unmade("line_removed", `Edit ${at.by} writes on what this one takes out: give one of the two.`);
      // Its alt text stands under it.
      let end = k + 1;
      while (/^ +\S/u.test(onMasters[end]?.text ?? "")) end++;
      for (const x of onMasters.slice(k, end)) Object.assign(x, { text: null, by: step.edit });
      asksOfMasters.push({ edit: step.edit, kind: "removed", said: l.words ?? "" });
      return;
    }
    const isOnLayout = /^(?:picture|group) "(?:[^"\\]|\\.)*" on the /u.test(l.text);
    if (isOnLayout) throw new Unmade("place_unfit", `The picture ${l.line} belongs to a layout: \`remove\` takes it out, and nothing else of it changes here.`);
    if ("line" in given && "box" in given) {
      if (l.box === null) throw new Unmade("no_box", `The line ${l.line} has no place of its own.`);
      claim(`${l.line}:place`, `the place of ${l.line}`);
      asksOfMasters.push({ edit: step.edit, kind: "place", said: "" });
      return put(at.text.replace(PLACE, () => placeLine(boxIn(given.box))));
    }
    if (!("line" in given)) throw new Unmade("place_unfit", `The line ${l.line} stands on many slides, by their master or layout: its words and its place change, and it goes, with \`{ line, words }\`, \`{ line, box }\` and \`{ remove }\`.`);
    const said = "words" in given ? given.words : "text" in given ? given.text : null;
    if (typeof said !== "string") throw new Unmade("edit_unread", "`words` is a string.");
    if (l.words === null) throw new Unmade("no_words", `The line ${l.line} has no words of its own to change.`);
    claim(`${l.line}:words`, `the words of ${l.line}`);
    asksOfMasters.push({ edit: step.edit, kind: "text", said: l.words });
    if ("words" in given) {
      if (said.trim() === "") throw new Unmade("words_empty", `No words would be left on ${l.line}: \`remove\` takes it out.`);
      return put(withMasterWords(at.text, said));
    }
    const typed = /^words on /u.test(l.text) ? said : filledIn(l.text, said);
    if (placeOf(typed) !== placeOf(l.text)) claim(`${l.line}:place`, `the place of ${l.line}`);
    put(`{${l.line}} ${typed}`);
  };

  /** The edit that took out the last slide there was. */
  let wentLast: number | null = null;
  /** The files of new and moved slides, named so that they sort after the slide they go after. */
  let made = 0;
  const nameAfter = (sheet: Sheet | null, isCopy = false): string => {
    const first = base.slides[0]?.file ?? "slides/01-a.md";
    const stem = sheet === null ? first.replace(/\d+.*$/u, (n) => `${"0".repeat(/^\d+/u.exec(n)?.[0].length ?? 2)}`) : sheet.file.replace(/\.md$/u, "");
    return `${stem}z${String(++made).padStart(4, "0")}${isCopy ? "-copy" : ""}.md`;
  };

  /** A slide that goes elsewhere is of the section it goes into: that of the slide it goes after, or of the first. */
  const intoSection = (head: Entry | undefined, after: Sheet | null): void => {
    if (head === undefined) return;
    const beside = after?.entries[0]?.text ?? base.files[base.slides[0]?.file ?? ""]?.split("\n")[0] ?? "";
    const its = SECTION.exec(beside)?.[0] ?? "";
    const text = head.text.replace(SECTION, "");
    const at = / · layout "(?:[^"\\]|\\.)*"/u.exec(text);
    head.text = at === null ? text : `${text.slice(0, at.index + at[0].length)}${its}${text.slice(at.index + at[0].length)}`;
  };

  const make = (step: Step, given: DeckEdit, among: () => readonly Sheet[]): void => {
    if (typeof given !== "object" || given === null) throw new Unmade("edit_unread", FORMS);
    const { edit } = step;
    const lineOf = (name: string): Laid => {
      const l = byName.get(name);
      if (l === undefined) throw new Unmade("line_unknown", `The file has no line ${name}.`);
      if (!named.has(edit)) named.set(edit, l);
      return l;
    };
    const find = (l: Laid): { readonly sheet: Sheet; readonly k: number } => {
      for (const sheet of among()) {
        const k = sheet.entries.findIndex((e) => e.laid === l);
        if (k >= 0) return { sheet, k };
      }
      throw new Unmade("line_removed", `Another edit takes the line ${l.line} out.`);
    };
    const claim: Claim = (what, said) => {
      const key = step.of === undefined ? what : `${edit}:${what}`;
      const by = taken.get(key);
      if (by !== undefined && by !== step) throw new Unmade("line_named_twice", `Another edit changes ${said} already.`);
      taken.set(key, step);
    };
    /** Where the block of the line at k ends: what stands further in than it, and a slide's whole file. */
    const endOf = ({ entries }: Sheet, k: number): number => {
      const l = entries[k]?.laid;
      if (l?.kind === "slide") return entries.length;
      // A paragraph further in is a line of its own, and no part of the one above it.
      if (l?.kind === "paragraph") return k + 1;
      const own = indentOf(entries[k]?.text ?? "");
      let end = k + 1;
      while (end < entries.length && indentOf(entries[end]?.text ?? "") > own) end++;
      return end;
    };
    /** Where new lines after the line at k go: past the block, and past what other edits put there. */
    const put = (sheet: Sheet, k: number, texts: readonly string[]): void => {
      let to = k;
      while (to < sheet.entries.length && sheet.entries[to]?.laid === undefined && sheet.entries[to]?.by !== undefined) to++;
      sheet.entries.splice(to, 0, ...texts.map((text) => ({ text: unnamed(text), by: [step] })));
    };
    const linesIn = (text: unknown): string[] => {
      if (typeof text !== "string") throw new Unmade("edit_unread", "`text` is a string.");
      const texts = text.replace(/\r\n?/gu, "\n").split("\n");
      if (texts.some((t) => t.trimStart().startsWith("⚑") || byName.has(NAMED.exec(t)?.[1] ?? ""))) throw new Unmade("text_unread", "A text holds a line as `read` gives it: no {name} of a line before it, and no line that starts with ⚑.");
      return texts;
    };
    /** A new line that begins with the sign its list draws, a `Ø` or a `§`, has that bullet, which the folder writes •. */
    const bulleted = (text: string, l: Laid): string => {
      const [, pad = "", sign = "", rest = ""] = /^( *)(\S{1,2}) (.*)$/su.exec(text) ?? [];
      const box = l.kind === "paragraph" ? l.under : l.line;
      return lines.some((x) => x.kind === "paragraph" && x.under === box && x.bullet === sign && !/^\w+[.)]$/u.test(sign)) ? `${pad}• ${rest}` : text;
    };
    const slidesAfter = (sheet: Sheet | null, texts: readonly string[]): void => {
      const heads = texts.flatMap((t, k) => (SLIDE.test(t) ? [k] : []));
      heads.forEach((k, i) => {
        const own = texts.slice(k, heads[i + 1]).filter((t) => t.trim() !== "");
        const made: Sheet = { file: nameAfter(sheet), slide: null, entries: own.map((text) => ({ text: unnamed(text), by: [step] })), edit };
        // Before the first slide there is none whose section it would go on with.
        if (sheet === null && made.entries[0] !== undefined && !SECTION.test(made.entries[0].text)) intoSection(made.entries[0], null);
        sheets.push(made);
      });
    };
    /** `texts` after line `l`: slides, boxes, rows or paragraphs, as what they begin with says. */
    const after = (l: Laid, texts: readonly string[]): void => {
      const news = texts.filter((t) => t.trim() !== "").map((t) => bulleted(t, l));
      if (news.length === 0) throw new Unmade("text_empty", "There are no words to write.");
      const { sheet, k } = find(l);
      const first = news[0] ?? "";
      if (SLIDE.test(first)) {
        if (l.kind !== "slide") throw new Unmade("place_unfit", "A new slide goes after a slide's own line, the one that begins with `# slide`.");
        return slidesAfter(sheet, news);
      }
      const isBox = l.part === "slide" && startsBox(first);
      if (l.kind === "slide" || isBox) {
        if (!isBox) throw new Unmade("text_unread", "After a slide's own line goes a new slide, `# slide · layout \"…\"` with its lines, or a new box of this one, as `text box · x 1.00 y 6.40 w 4.00 h 0.50: Words`.");
        // After a box a new one is drawn right in front of it; after the slide's own line, in front of all.
        const notes = sheet.entries.findIndex((e) => e.laid?.kind === "notes");
        let top = l.under === null ? l : undefined;
        for (let up: Laid | undefined = l; top === undefined && up !== undefined; up = up.under === null ? undefined : byName.get(up.under)) if (up.kind === "box" && up.under === null) top = up;
        const to = l.kind === "slide" ? (notes < 0 ? sheet.entries.length : notes) : endOf(sheet, find(top ?? l).k);
        return put(sheet, to, news);
      }
      if (l.kind === "box" || l.kind === "notes") {
        if (isRow(first) !== (l.text.includes("table ") && sheet.entries.some((e) => e.laid?.under === l.line && e.laid.kind === "row")))
          throw new Unmade("text_unread", isRow(first) ? `${l.line} is no table, and only a table takes a row.` : "After a table's own line goes a row, `| a | b |`.");
        const pad = " ".repeat(indentOf(sheet.entries[k]?.text ?? "") + 2);
        return put(sheet, k + 1, news.map((t) => `${pad}${t}`));
      }
      if (l.kind === "row" && !news.every(isRow)) throw new Unmade("between_rows", `The line ${l.line} is a row, and after it goes a row, \`| a | b |\`; words under the table are a box of their own, after the table's own line.`);
      const pad = l.pad;
      put(sheet, endOf(sheet, k), news.map((t) => `${pad}${t}`));
    };
    /** Puts other words on a line, a paragraph for each, and nothing else of it. */
    const reword = (l: Laid, words: string): void => {
      const { sheet, k } = find(l);
      const entry = sheet.entries[k];
      if (entry === undefined) return;
      claim(`${l.line}:words`, `the words of ${l.line}`);
      if (words === l.words) return;
      const given = words.replace(/\r\n?/gu, "\n").split("\n");
      const said = given.map(plain);
      const first = given[0] ?? "";
      if (l.kind === "alt") return wrote(entry, `${l.pad}${/^alt(?: title)?:/u.exec(l.text)?.[0] ?? "alt:"} ${said.join("↵")}`, step);
      if (words.trim() === "" && l.kind !== "notes")
        throw new Unmade("words_empty", `No words would be left on ${l.line}: \`remove\` takes the ${l.kind === "paragraph" ? "paragraph" : "box"} out.`);
      if (l.kind === "paragraph") {
        wrote(entry, lineAs(entry, l, `${l.mark}${reworded(l.text.slice(l.mark.length), first)}`), step);
        return put(sheet, k + 1, said.slice(1).map((t) => `${l.pad}${l.mark}${t}`));
      }
      const own = sheet.entries.slice(k + 1, endOf(sheet, k)).filter((e) => e.laid?.kind === "paragraph" && e.laid.under === l.line);
      const has = l.kind === "box" && wordsOf(l.text) !== null;
      if (l.kind !== "notes" && !has && own.length === 0) throw new Unmade("no_words", `The line ${l.line} has no words of its own to change.`);
      if (has && own.length === 0) {
        wrote(entry, withWords(entry.text, reworded(wordsOf(l.text) ?? "", first)), step);
        return put(sheet, k + 1, said.slice(1).map((t) => `${" ".repeat(indentOf(entry.text) + 2)}${t}`));
      }
      for (const e of own) claim(`${e.laid?.line ?? ""}:words`, `the words of ${e.laid?.line ?? ""}`);
      // A paragraph whose words stay keeps its marks; one that stands for another keeps its bullet and level.
      const at = given.length === 1 && first === "" ? [] : paired(own.map((e) => e.laid?.words ?? ""), given);
      let last = own.at(-1);
      let to = k + 1;
      at.forEach((i, j) => {
        const e = i === null ? undefined : own[i];
        if (e?.laid !== undefined) {
          if (e.laid.words !== given[j]) wrote(e, lineAs(e, e.laid, `${e.laid.mark}${reworded(e.laid.text.slice(e.laid.mark.length), given[j] ?? "")}`), step);
          to = sheet.entries.indexOf(e) + 1;
          last = e;
          return;
        }
        const like = last?.laid;
        sheet.entries.splice(to++, 0, { text: like === undefined ? `  ${said[j] ?? ""}` : `${like.pad}${like.mark}${said[j] ?? ""}`, by: [step] });
      });
      own.forEach((e, i) => {
        if (!at.includes(i)) drop(sheet.entries, sheet.entries.indexOf(e), 1, step);
      });
    };
    const picture = (bytes: unknown): string => {
      if (!(bytes instanceof Uint8Array)) throw new Unmade("edit_unread", "`bytes` are the picture's, as a Uint8Array.");
      const name = `picture-${pictures.size + 1}.${extensionOf(bytes)}`;
      pictures.set(name, bytes);
      return name;
    };
    const altLine = (sheet: Sheet, k: number, alt: string): void => {
      const box = sheet.entries[k]?.laid;
      const own = sheet.entries.find((e) => e.laid?.kind === "alt" && e.laid.under === box?.line && e.laid.text.startsWith("alt:"));
      const text = `${" ".repeat(indentOf(sheet.entries[k]?.text ?? "") + 2)}alt: ${oneLine(alt)}`;
      if (own === undefined) sheet.entries.splice(k + 1, 0, { text, by: [step] });
      else {
        claim(`${own.laid?.line ?? ""}:words`, `the words of ${own.laid?.line ?? ""}`);
        wrote(own, text, step);
      }
    };

    const [name] = ["line", "after", "remove", "move"].flatMap((k) => (k in given ? [(given as Readonly<Record<string, unknown>>)[k]] : []));
    const shape = typeof name === "string" ? byName.get(name) : undefined;
    const drawn = shape === undefined ? masters.find((m) => m.line === name) : undefined;
    if (drawn !== undefined) return inMaster(drawn, given, step, claim);
    if (shape?.point !== undefined) return inDiagram(shape, given, { lineOf, find, endOf, step, claim });
    if ("line" in given && "text" in given) {
      const l = lineOf(given.line);
      const [first = "", ...more] = linesIn(given.text);
      claim(`${l.line}:text`, `the line ${l.line}`);
      const { sheet, k } = find(l);
      const entry = sheet.entries[k];
      if (entry === undefined) return;
      if (l.kind === "slide") {
        if (!SLIDE.test(first)) throw new Unmade("text_unread", "A slide's own line begins with `# slide`, as `read` gives it.");
        claim(`${l.line}:slide`, `the slide ${l.line}`);
        const layout = / · layout "/u.test(first) ? "" : (/ · layout "(?:[^"\\]|\\.)*"/u.exec(l.text)?.[0] ?? "");
        const typed = `${layout}${first.replace(SLIDE, "")}`;
        // The section the line had is not asked for anew where the slide went into another.
        const [had, is] = [SECTION.exec(l.text)?.[0], SECTION.exec(entry.text)?.[0] ?? ""];
        const rest = had === undefined ? typed : typed.replace(had, () => is);
        wrote(entry, entry.text.replace(/^(# \{[a-z0-9]+\} slide \d+).*$/u, (_, head: string) => `${head}${rest}`), step);
      } else if (l.kind === "box") {
        // What the text has as the line had it is not asked for, and stays as another edit made it.
        let asked = filledIn(l.text, first);
        if (placeOf(asked) !== placeOf(l.text)) claim(`${l.line}:place`, `the place of ${l.line}`);
        else asked = asked.replace(PLACE, () => placeOf(entry.text));
        if (wordsOf(asked) !== wordsOf(l.text)) claim(`${l.line}:words`, `the words of ${l.line}`);
        else asked = withWords(asked, wordsOf(entry.text));
        // The folder says of a diagram that its words cannot be typed there.
        const kept = /kept as is, text not editable here/u.exec(entry.text)?.[0];
        wrote(entry, lineAs(entry, l, kept === undefined ? asked : asked.replace("kept as is", kept)), step);
      } else if (l.kind === "row") {
        if (!isRow(first)) throw new Unmade("text_unread", "A row's line is `| a | b |`, as `read` gives it.");
        setRow(entry, l, between(first), step, claim);
      } else if (l.kind === "chart") wrote(entry, `${l.pad}${withAsks(l.text, first)}`, step);
      else if (l.kind !== "notes") {
        claim(`${l.line}:words`, `the words of ${l.line}`);
        wrote(entry, lineAs(entry, l, first), step);
      }
      if (more.some((t) => t.trim() !== "")) after(l, more);
      return;
    }
    if ("line" in given && "words" in given) {
      if (typeof given.words !== "string") throw new Unmade("edit_unread", "`words` is a string.");
      return reword(lineOf(given.line), given.words);
    }
    if ("line" in given && "box" in given) {
      const l = lineOf(given.line);
      const box = boxIn(given.box);
      if (l.box === null) throw new Unmade("no_box", `The line ${l.line} has no place of its own: name a box.`);
      claim(`${l.line}:place`, `the place of ${l.line}`);
      const { sheet, k } = find(l);
      const entry = sheet.entries[k];
      if (entry !== undefined) wrote(entry, entry.text.replace(PLACE, () => placeLine(box)), step);
      return;
    }
    if ("after" in given && "text" in given) {
      if (given.after !== null) return after(lineOf(given.after), linesIn(given.text));
      const news = linesIn(given.text).filter((t) => t.trim() !== "");
      if (!SLIDE.test(news[0] ?? "")) throw new Unmade("place_unfit", "First of all goes a new slide, `# slide · layout \"…\"` with its lines under it: anything else goes after a line of the file.");
      return slidesAfter(null, news);
    }
    if ("remove" in given) {
      const l = lineOf(given.remove);
      const { sheet, k } = find(l);
      if (l.kind === "alt") {
        claim(`${l.line}:words`, `the words of ${l.line}`);
        const entry = sheet.entries[k];
        return entry === undefined ? undefined : wrote(entry, `${l.pad}${/^alt(?: title)?:/u.exec(l.text)?.[0] ?? "alt:"} `, step);
      }
      if (l.kind === "slide") {
        drop(sheet.entries, 0, sheet.entries.length, step);
        sheets = sheets.filter((s) => s !== sheet);
        if (sheets.length === 0) wentLast = edit;
        return;
      }
      const from = l.kind === "notes" ? k + 1 : k;
      return drop(sheet.entries, from, endOf(sheet, k) - from, step);
    }
    if ("slide" in given) {
      const l = lineOf(given.slide);
      if (l.kind !== "slide") throw new Unmade("place_unfit", "`slide` names a slide's own line, the one that begins with `# slide`.");
      if (given.hidden === undefined && given.layout === undefined) throw new Unmade("edit_unread", "Give `hidden`, `layout` or both.");
      if (given.layout !== undefined && base.layouts[given.layout] === undefined) throw new Unmade("layout_unknown", `The deck has no layout ${JSON.stringify(given.layout)}: it has ${Object.keys(base.layouts).map((n) => JSON.stringify(n)).join(", ")}.`);
      claim(`${l.line}:slide`, `the slide ${l.line}`);
      const { sheet, k } = find(l);
      const head = sheet.entries[k];
      if (head === undefined) return;
      const [, start = "", rest = ""] = /^(# \{[a-z0-9]+\} slide \d+)(.*)$/u.exec(head.text) ?? [];
      const layout = / · layout "(?:[^"\\]|\\.)*"/u;
      const laid = given.layout === undefined ? rest : rest.replace(layout, () => ` · layout ${JSON.stringify(given.layout)}`);
      const shown = given.hidden === undefined ? laid : `${laid.replace(/ · hidden(?= · |$)/u, "")}${given.hidden ? " · hidden" : ""}`;
      return wrote(head, `${start}${shown}`, step);
    }
    if ("move" in given) return moved(given, { lineOf, find, endOf, step, claim });
    if ("cell" in given) {
      const l = cellRows.get(given.cell);
      if (l === undefined) throw new Unmade("cell_unknown", `The file has no cell ${given.cell}.`);
      if (typeof given.value !== "string") throw new Unmade("edit_unread", "`value` is a string.");
      if (!named.has(edit)) named.set(edit, l);
      const { sheet, k } = find(l);
      const entry = sheet.entries[k];
      if (entry !== undefined) setCell(entry, l, given.cell, cellWords(l.cells?.find((c) => c.cell === given.cell)?.text ?? "", given.value), step, claim);
      return;
    }
    if ("columnAfter" in given || "removeColumn" in given) {
      const name = "columnAfter" in given ? given.columnAfter : given.removeColumn;
      const l = cellRows.get(name);
      if (l === undefined) throw new Unmade("cell_unknown", `The file has no cell ${name}.`);
      if (!named.has(edit)) named.set(edit, l);
      const rows = lines.filter((r) => r.kind === "row" && r.under === l.under);
      const values = "columnAfter" in given ? given.values : null;
      if (values !== null && (!Array.isArray(values) || values.length !== rows.length || !values.every((v) => typeof v === "string")))
        throw new Unmade("values_unfit", `The table has ${rows.length} rows: give \`values\` a text for each, "" for an empty cell.`);
      columns.add(step);
      const stand = rows.flatMap((r, i) => {
        // A row that another edit takes out has no cell to give.
        const entry = among().flatMap((s) => s.entries).find((e) => e.laid === r);
        return entry === undefined ? [] : [{ entry, l: r, text: values === null ? null : cellWords("", values[i] ?? "") }];
      });
      if (stand.length === 0) find(l);
      if (values !== null && step.of === undefined) added.push({ edit, values: stand.map((r) => r.text ?? "") });
      return setColumn(stand, l.cells?.findIndex((c) => c.cell === name) ?? -1, step, claim);
    }
    if ("chart" in given) {
      const l = lineOf(given.chart);
      if (l.chart === undefined) throw new Unmade("no_chart", `The line ${l.line} is no chart's own line.`);
      if ("workbook" in given) {
        if (!(given.workbook instanceof Uint8Array)) throw new Unmade("edit_unread", "`workbook` is the workbook's bytes, as a Uint8Array.");
        if (step.of !== undefined) throw new Unmade("edit_unread", "A chart on a slide like another one takes its figures from a workbook in a later call.");
        if (l.chart.source === null) throw new Unmade("not_linked", "The chart's figures are packed in the deck and come from no workbook elsewhere: give them as `series`.");
        find(l);
        for (const x of sheets.flatMap((s) => s.entries)) if (x.laid?.kind === "chart" && x.laid.under === l.line && /^(?:series|categories)/u.test(x.laid.text)) claim(`${x.laid.line}:text`, `the line ${x.laid.line}`);
        remarked.push({ on: l, isNew: true, edit });
        workbooks.push({ edit, line: l, bytes: given.workbook });
        return claim(`${l.line}:chart`, `the figures of ${l.line}`);
      }
      if (l.chart.readOnly !== null) throw new Unmade("chart_fixed", `The chart's figures cannot be changed here: ${l.chart.readOnly}.`);
      claim(`${l.line}:chart`, `the figures of ${l.line}`);
      const { sheet, k } = find(l);
      return figuresPut({ chart: l.chart, entries: sheet.entries, from: k + 1, to: endOf(sheet, k), step, claim }, given);
    }
    if ("picture" in given) {
      const l = lineOf(given.picture);
      if (!/^(?:.* · )?picture\b/u.test(pieceHeadOf(l.text).label)) throw new Unmade("no_picture", `The line ${l.line} is no picture's.`);
      claim(`${l.line}:picture`, `the image of ${l.line}`);
      const { sheet, k } = find(l);
      const entry = sheet.entries[k];
      if (entry === undefined) return;
      const isEmpty = !sheet.entries.some((e) => e.laid?.kind === "alt" && e.laid.under === l.line);
      if (isEmpty && (given.alt ?? "").trim() === "") throw new Unmade("alt_missing", `The place ${l.line} holds no picture yet, and a new one says what it shows, for people who cannot see it: give it as \`alt\`.`);
      wrote(entry, withWords(entry.text, picture(given.bytes)), step);
      if (given.alt !== undefined) altLine(sheet, k, given.alt);
      return;
    }
    if ("on" in given) {
      const l = lineOf(given.on);
      if (l.kind !== "slide") throw new Unmade("place_unfit", "`on` names a slide's own line, the one that begins with `# slide`.");
      const { sheet } = find(l);
      if (typeof given.alt !== "string" || given.alt.trim() === "") throw new Unmade("alt_missing", "A new picture says what it shows, for people who cannot see it: give it as `alt`.");
      const box = given.box === undefined ? "" : placeLine(boxIn(given.box));
      const notes = sheet.entries.findIndex((e) => e.laid?.kind === "notes");
      return put(sheet, notes < 0 ? sheet.entries.length : notes, [`picture${box}: ${picture(given.bytes)}`, `  alt: ${oneLine(given.alt)}`]);
    }
    if ("like" in given) {
      if (step.of !== undefined) throw new Unmade("edit_unread", "The `edits` of a slide like another one hold no `like` of their own.");
      const l = lineOf(given.like);
      const to = given.after === null ? null : lineOf(given.after);
      if (l.kind !== "slide" || (to !== null && to.kind !== "slide")) throw new Unmade("place_unfit", "`like` and `after` name slides' own lines, those that begin with `# slide`.");
      const source = base.slides.find((s) => s.anchor === l.line);
      const own = (base.files[source?.file ?? ""] ?? "").replace(/\n$/u, "").split("\n");
      const before = to === null ? null : find(to).sheet;
      const copy: Sheet = {
        file: nameAfter(before, true),
        slide: null,
        entries: own.map((text, k) => {
          const laid = at.get(`${source?.file ?? ""}:${k}`);
          return { text, by: [step], ...(laid === undefined ? {} : { laid }) };
        }),
        edit,
      };
      intoSection(copy.entries[0], before);
      if (given.edits !== undefined && !Array.isArray(given.edits)) throw new Unmade("edit_unread", "`edits` is a list of edits.");
      const found = byWords(lines.filter((x) => x.slideId === l.slideId), [], [...(given.edits ?? []).entries()]);
      for (const r of found.refused) throw new Unmade(r.code, r.said, r.lines);
      for (const [k, e] of (given.edits ?? []).entries()) {
        const its = isByWords(e) ? found.edits.get(k) : e;
        if (its !== undefined) make({ edit, of: step }, its, () => [copy]);
      }
      sheets.push(copy);
      return;
    }
    if ("comment" in given || "answer" in given || "settle" in given || "reopen" in given || "uncomment" in given) return remark(given, { lineOf, find, endOf, step, claim });
    throw new Unmade("edit_unread", FORMS);
  };

  interface Tools {
    readonly lineOf: (name: string) => Laid;
    readonly find: (l: Laid) => { readonly sheet: Sheet; readonly k: number };
    readonly endOf: (sheet: Sheet, k: number) => number;
    readonly claim: Claim;
    readonly step: Step;
  }
  /** Other words in a shape of a diagram, which is all that changes of one here. */
  const inDiagram = (l: Laid, given: DeckEdit, { lineOf, find, step, claim }: Tools): void => {
    if (step.of !== undefined) throw new Unmade("diagram_fixed", "The words of a diagram on a slide like another one change in a later call.");
    const said = "line" in given ? ("words" in given ? given.words : "text" in given ? given.text.trim() : undefined) : undefined;
    if (said === undefined) throw new Unmade("diagram_fixed", DIAGRAM);
    if (typeof said !== "string") throw new Unmade("edit_unread", "`words` is a string.");
    if ("text" in given && matchText(said) !== said.replace(/\\(?=[^\p{L}\p{N}\s])/gu, "")) throw new Unmade("text_unread", "The words of a diagram's shape take no marks and no links here: give them as `words`.");
    claim(`${lineOf(l.line).line}:words`, `the words of ${l.line}`);
    const box = byName.get(l.under ?? "");
    if (box !== undefined) find(box), remarked.push({ on: box, isNew: true, edit: step.edit });
    const words = linesOf("words" in given ? said : said.split(" ¶ ").map(wordsRead).join("\n"));
    if (words !== l.words) diagrams.push({ edit: step.edit, line: l, text: words.replaceAll("\v", "↵") });
  };
  /** A comment put on a slide or a box, or something done with one that is there. */
  const remark = (given: Extract<DeckEdit, { comment: string } | { answer: string } | { settle: string } | { reopen: string } | { uncomment: string }>, { lineOf, find, step, claim }: Tools): void => {
    const { edit } = step;
    if (step.of !== undefined) throw new Unmade("edit_unread", "A slide like another one has no comments yet: a later call puts one on it.");
    if ("text" in given && (typeof given.text !== "string" || given.text.trim() === "")) throw new Unmade("text_empty", "A comment has words: give them as `text`.");
    if ("comment" in given) {
      const on = lineOf(given.comment);
      const l = on.point === undefined ? on : (byName.get(on.under ?? "") ?? on);
      if (l.part === "notes") throw new Unmade("place_unfit", "A comment goes on a slide's own line or on a box of it, and not in its notes.");
      const { sheet } = find(l);
      if (sheet.slide !== null && byName.get(sheet.slide)?.slideId !== l.slideId) throw new Unmade("line_named_twice", ELSEWHERE);
      remarked.push({ on: l, isNew: true, edit });
      comments.push({ edit, op: { op: "comment", slide: l.slideId as SlideKey, shape: l.shape, text: linesOf(given.text) } });
      return;
    }
    const [id, op] = "answer" in given ? [given.answer, "answer" as const] : "settle" in given ? [given.settle, "settle" as const] : "reopen" in given ? [given.reopen, "reopen" as const] : [given.uncomment, "remove" as const];
    const at = threads.get(id);
    if (at === undefined) throw new Unmade("comment_unknown", `The file has no comment ${id}.`);
    if (!named.has(edit)) named.set(edit, at.on);
    // A comment goes with its answers, and an answer by itself.
    const takes = (gone: string, x: string): boolean => x === gone || threads.get(x)?.thread === gone;
    if (comments.some((c) => c.op.op !== "comment" && ((c.op.op === "remove" && takes(c.op.id, id)) || (op === "remove" && takes(id, c.op.id))))) throw new Unmade("comment_removed", "One edit takes the comment out and another asks something of it: give one of the two.");
    if (op !== "answer") claim(`${op === "remove" ? id : at.thread}:comment`, `the comment ${id}`);
    if (sheets.every((s) => s.slide === null || s.entries.every((e) => e.laid?.slideId !== at.on.slideId))) throw new Unmade("line_removed", "Another edit takes the slide of the comment out.");
    remarked.push({ on: at.on, isNew: false, edit });
    comments.push({ edit, op: op === "answer" ? { op, id, text: "text" in given ? linesOf(given.text) : "" } : { op, id } });
  };
  const moved = (given: Extract<DeckEdit, { move: string }>, { lineOf, find, endOf, claim, step }: Tools): void => {
    const l = lineOf(given.move);
    if ("section" in given && l.kind !== "slide") throw new Unmade("place_unfit", "Only a slide goes into a section.");
    const last = "section" in given ? base.slides.findLast((s) => s.section === given.section && s.anchor !== l.line) : undefined;
    if ("section" in given && last === undefined) throw new Unmade("section_unknown", `The deck has no section ${JSON.stringify(given.section)} with another slide in it: \`section "…"\` on a slide's own line names a new one.`);
    const target = "section" in given ? (last?.anchor ?? null) : "after" in given ? given.after : given.under;
    const to = target === null ? null : lineOf(target);
    const isUnder = "under" in given;
    claim(`${l.line}:where`, `where ${l.line} stands`);
    if (to === l) throw new Unmade("place_unfit", "A line does not go after itself.");
    if (to?.point !== undefined) throw new Unmade("diagram_fixed", DIAGRAM);
    if (l.kind === "slide") {
      if (to !== null && to.kind !== "slide") throw new Unmade("place_unfit", "A slide goes after a slide's own line, the one that begins with `# slide`, or first with `under: null`.");
      const { sheet } = find(l);
      const before = to === null ? null : find(to).sheet;
      sheet.file = nameAfter(before);
      sheet.edit = step.edit;
      moves.set(step, l);
      const head = sheet.entries[0];
      intoSection(head, before);
      return head === undefined ? undefined : wrote(head, head.text, step);
    }
    if (to === null) throw new Unmade("place_unfit", "Only a slide goes first of all: name the line this one goes under.");
    const isBox = l.kind === "box";
    const fits = isBox ? to.part === "slide" && (to.kind === "box" || to.kind === "slide") : l.kind === "row" ? to.kind === "row" || (isUnder && to.kind === "box") : l.kind === "paragraph" && (to.kind === "paragraph" || to.kind === "box" || to.kind === "notes");
    if (!fits) throw new Unmade("place_unfit", `The line ${l.line} does not go ${isUnder ? "under" : "after"} ${to.line}: a box goes after a box or under a slide, a paragraph after a paragraph or under a box, a row after a row or under a table.`);
    const into = to.kind === "slide" ? null : isUnder ? to.line : to.under;
    if (isBox && into !== l.under)
      throw new Unmade("place_unfit", `A box goes into no group here, and out of none: \`remove\` ${l.line}, and write it anew where it is to stand.`);
    const from = find(l);
    const end = endOf(from.sheet, from.k);
    const block = from.sheet.entries.slice(from.k, end);
    const goal = find(to);
    if (goal.sheet !== from.sheet && remarked.some((r) => r.isNew && block.some((e) => e.laid === r.on))) throw new Unmade("line_named_twice", ELSEWHERE);
    if (block.some((e) => e.laid === to)) throw new Unmade("place_unfit", "A line does not go under itself.");
    from.sheet.entries.splice(from.k, end - from.k);
    const k = goal.sheet.entries.findIndex((e) => e.laid === to);
    const toPad = indentOf(goal.sheet.entries[k]?.text ?? "");
    // Under a slide a box goes first, behind all others; under a box a line goes in one level.
    const inner = to.kind === "slide" ? 0 : isUnder || (l.kind === "paragraph" && to.kind !== "paragraph") ? toPad + 2 : l.kind === "paragraph" ? to.pad.length : toPad;
    const ownBase = l.kind === "paragraph" ? l.pad.length : indentOf(block[0]?.text ?? "");
    moves.set(step, l);
    const shifted = block.map((e): Entry => {
      const entry: Entry = { ...e, shift: (e.shift ?? 0) + inner - ownBase };
      wrote(entry, `${" ".repeat(Math.max(0, indentOf(e.text) - ownBase + inner))}${e.text.trimStart()}`, step);
      return entry;
    });
    const notes = goal.sheet.entries.findIndex((e) => e.laid?.kind === "notes");
    const place = to.kind === "slide" ? (isUnder ? 1 : notes < 0 ? goal.sheet.entries.length : notes) : isUnder ? k + 1 : endOf(goal.sheet, k);
    goal.sheet.entries.splice(place, 0, ...shifted);
  };

  const sought = byWords(lines, masters, edits);
  refused.push(...sought.refused);
  const all = (edit: number): readonly number[] => sought.together.get(edit) ?? [edit];
  for (const [edit, given] of edits)
    try {
      const its = isByWords(given) ? sought.edits.get(edit) : given;
      // Its words were not found, or an edit before it writes its line for both.
      if (its !== undefined) make({ edit }, its, () => sheets);
    } catch (e) {
      if (!(e instanceof Unmade)) throw e;
      const { code, message, lines } = e;
      refused.push(...all(edit).map((k) => ({ edit: k, code, said: message, ...(lines === undefined ? {} : { lines }) })));
    }
  for (const table of new Set([...columns].flatMap((by) => named.get(by.edit)?.under ?? []))) {
    const all = sheets.flatMap((s) => s.entries);
    const beside = all.find((e) => e.laid?.kind === "row" && e.laid.under === table && (e.by ?? []).some((by) => columns.has(by)));
    const from = all.findIndex((e) => e.laid?.line === table);
    const to = all.findIndex((e, k) => k > from && indentOf(e.text) <= indentOf(all[from]?.text ?? ""));
    for (const e of from < 0 ? [] : all.slice(from + 1, to < 0 ? undefined : to)) if (e.laid === undefined && isRow(e.text) && beside?.laid !== undefined) fitRow(e, beside, beside.laid);
  }
  if (sheets.length === 0 && wentLast !== null) refused.push({ edit: wentLast, code: "last_slide", said: "The deck would have no slide left: put another one in with the same call, or change this one." });
  // A table without a row is none.
  const emptied = Map.groupBy([...gone].filter(([r]) => r.kind === "row"), ([r]) => r.under);
  for (const [name, rows] of emptied) {
    const all = sheets.flatMap((s) => s.entries);
    const table = all.findIndex((e) => e.laid?.line === name);
    const end = all.findIndex((e, k) => k > table && indentOf(e.text) <= indentOf(all[table]?.text ?? ""));
    if (table < 0 || all.slice(table, end).some((e) => isRow(e.text))) continue;
    refused.push({ edit: Math.max(...rows.map(([, k]) => k)), code: "last_row", said: `The table ${name ?? ""} would have no row left: \`remove\` its own line to take the table out.` });
  }

  const files = new Map<string, string>(Object.entries(base.files).filter(([f]) => !f.startsWith("slides/")));
  const from = new Map<string, (readonly number[])[]>();
  const on = new Map<string, readonly number[]>();
  const within = new Map<string, number[]>();
  const touched = (l: Laid, ks: readonly number[]): void => void within.set(l.under ?? l.line, [...(within.get(l.under ?? l.line) ?? []), ...ks]);
  for (const s of sheets) {
    files.set(s.file, `${s.entries.map((e) => e.text).join("\n")}\n`);
    from.set(s.file, s.entries.map((e) => [...new Set((e.by ?? []).map((by) => by.edit))]));
    if (s.slide !== null) for (const e of s.entries) if (e.laid !== undefined && e.by !== undefined) (on.set(e.laid.line, e.by.map((by) => by.edit)), touched(e.laid, e.by.map((by) => by.edit)));
  }
  if (onMasters.some((x) => x.by !== undefined)) {
    const left = onMasters.filter((x) => x.text !== null);
    files.set(MASTER_MD, left.map((x) => x.text).join("\n"));
    from.set(MASTER_MD, left.map((x) => (x.by === undefined ? [] : [x.by])));
  }
  for (const [l, k] of [...gone, ...[...named].map(([k, l]) => [l, k] as const)]) if (!comments.some((c) => c.edit === k)) touched(l, [k]);
  const claims = new Map([...taken].flatMap(([what, by]) => (by.of === undefined ? [[what, by.edit] as const] : [])));
  const did = new Set([...gone.values(), ...[...moves.keys()].map((by) => by.edit), ...[...comments, ...diagrams, ...workbooks, ...asksOfMasters].map((x) => x.edit)]);
  for (const s of sheets)
    for (const e of s.entries) if (e.laid === undefined || s.slide === null || e.text !== (base.files[e.laid.file] ?? "").split("\n")[e.laid.at]) for (const by of e.by ?? []) for (const k of all(by.edit)) did.add(k);
  return { files, from, on, within, did, together: sought.together, refused, comments, diagrams, workbooks, onMasters: asksOfMasters, claims, columns: added, pictures, gone, named, moves: new Set([...moves.keys()].map((by) => by.edit)), sheetEdit: (file) => sheets.find((s) => s.file === file)?.edit };
}

/** A chart's line with how its series is drawn, `· colour accent1`, where the line typed in its place leaves that out. */
function withAsks(was: string, typed: string): string {
  if (!/^series "/u.test(was) || !/^series "/u.test(typed)) return typed;
  const asks = (t: string): string[] => t.split(" · ").filter((x) => /^(?:colour |as |on |data labels)/u.test(x));
  const word = (x: string): string => x.split(" ")[0] ?? "";
  const own = asks(typed).map(word);
  return [typed, ...asks(was).filter((x) => !own.includes(word(x)))].join(" · ");
}

/** A text's lines, however a program ends them. */
const linesOf = (text: string): string => text.replace(/\r\n?/gu, "\n");
const ELSEWHERE = "One edit puts a comment on the box and another puts the box on another slide: ask for the comment in a later call.";
const DIAGRAM = "The line is a shape of a SmartArt diagram: its words change, with `{ line, words }`, and no shape comes, goes or moves here, nor does another line go under it.";

const FORMS =
  "An edit is one of { line, text }, { line, words }, { line, box }, { find, text }, { after, text }, { remove }, { move, after }, { move, under }, { move, section }, { slide, hidden, layout }, { cell, value }, { columnAfter, values }, { removeColumn }, { chart, title, categories, series }, { chart, workbook }, { picture, bytes }, { on, bytes, alt }, { like, after, edits }, { comment, text }, { answer, text }, { settle }, { reopen } and { uncomment }.";
