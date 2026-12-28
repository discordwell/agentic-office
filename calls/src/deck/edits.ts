// Edits as the folder's files with them made. The deck stands as a file of lines for each slide; an edit puts other words
// or facts on a line, lines after it, takes a block out or somewhere else, or brings a slide like another one. What a
// text leaves out of a box's place and looks stays as it is. Each line of the files keeps the edit it comes from, since a
// save answers by line.
import { markedText } from "@agentic-office/contracts/marks";
import { kindOf } from "@agentic-office/deck/facts";
import type { DeckBase } from "@agentic-office/deck/folder";
import { cellText, holdsBox, isShapeName, newKind, oneLine, pieceHeadOf, wordsAt } from "@agentic-office/service/ao/deck";
import type { Refusal } from "../types.ts";
import { paired } from "./align.ts";
import { figuresPut } from "./figures.ts";
import { reworded } from "./reworded.ts";
import { asLine, type Laid } from "./lines.ts";
import type { DeckEdit } from "./types.ts";

export type Numbered = readonly (readonly [number, DeckEdit])[];

/** A line of a slide's file as it will be. */
export interface Entry {
  text: string;
  /** The line of the file given it stands for. */
  readonly laid?: Laid;
  edit?: number;
}
interface Sheet {
  file: string;
  /** The slide whose file it is; null for a new one. */
  readonly slide: string | null;
  readonly entries: Entry[];
  edit?: number;
}

export interface Written {
  readonly files: ReadonlyMap<string, string>;
  /** The edit each line of a file comes from. */
  readonly from: ReadonlyMap<string, readonly (number | undefined)[]>;
  readonly refused: readonly Refusal[];
  /** The pictures the edits bring, by the names their lines give them. */
  readonly pictures: ReadonlyMap<string, Uint8Array>;
  /** The edit that brought a slide's file, or moved it. */
  sheetEdit(file: string): number | undefined;
  /** The lines of the file given that an edit takes out. */
  readonly gone: ReadonlyMap<Laid, number>;
  /** The line of the file given that an edit names. */
  readonly named: ReadonlyMap<number, Laid>;
}

/** What an edit asks that cannot be done as it is given. */
export class Unmade extends Error {
  readonly code: string;
  constructor(code: string, said: string) {
    super(said);
    this.code = code;
  }
}

const indentOf = (text: string): number => text.length - text.trimStart().length;
const isRow = (text: string): boolean => /^\s*\|/u.test(text);
/** Plain words in the notation of a line: each character a mark is made of stands for itself. */
export const plain = (words: string): string => oneLine(markedText([{ t: "text", text: words, marks: [] }], []));
const inch = (points: number): string => String(Math.round((points / 72) * 1e4) / 1e4);
/** What the folder would read as a line of the file: a name in braces, or what ao says of a line. */
const NO_WORDS = /^\s*(?:#?\s*\{[0-9a-z]{6}\}|⚑)/u;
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
  const [old, now] = [pieceHeadOf(was), pieceHeadOf(typed)];
  const isNamed = now.label !== "" && (now.label === old.label || old.label.startsWith(`${now.label} · `));
  if (!isNamed)
    throw new Unmade("text_unread", `A box's line begins with what the box is, here \`${old.label}\`: write the line as \`read\` gives it, or give \`words\` in place of \`text\` to change its words alone.`);
  const at = /(?:^| · )(x \S+ y \S+ w \S+ h \S+)/u;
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
/** A box's line with other words, or none. */
const withWords = (line: string, words: string | null): string => {
  const at = wordsAt(line);
  const head = at >= 0 ? line.slice(0, at) : line.replace(/:\s*$/u, "");
  return words === null ? head : `${head}: ${words}`;
};

/** A row's line with these texts in its cells, each under the anchor its own had: in their order, or by their words where one is new or gone. */
function rowOf(laid: Laid, texts: readonly string[]): string {
  const cells = laid.cells ?? [];
  const same = cells.length === texts.length;
  let left = [...cells];
  const at = texts.map((text, k) => {
    if (same) return cells[k];
    const i = left.findIndex((c) => c.text === text);
    if (i < 0) return undefined;
    const hit = left[i];
    left = left.slice(i + 1);
    return hit;
  });
  return `| ${texts.map((t, k) => (at[k] === undefined ? t : `{${at[k]?.cell ?? ""}} ${t}`)).join(" | ")} |`;
}
/** The words between a row's bars, as written. */
const cellsIn = (row: string): string[] => {
  const inner = row.trim().replace(/^\|/u, "").replace(/(?<!\\)\|$/u, "");
  return inner.split(/(?<!\\)\|/u).map((c) => c.trim());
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

export function written(base: DeckBase, lines: readonly Laid[], edits: Numbered): Written {
  const refused: Refusal[] = [];
  const pictures = new Map<string, Uint8Array>();
  const byName = new Map(lines.map((l) => [l.line, l] as const));
  const cellRows = new Map(lines.flatMap((l) => (l.cells ?? []).map((c) => [c.cell, l] as const)));
  const at = new Map(lines.map((l) => [`${l.file}:${l.at}`, l] as const));
  const named = new Map<number, Laid>();
  const taken = new Map<string, number>();
  const gone = new Map<Laid, number>();
  /** Takes these lines out of a slide. */
  const drop = (entries: Entry[], from: number, count: number, edit: number): void => {
    for (const e of entries.splice(from, count)) if (e.laid !== undefined) gone.set(e.laid, edit);
  };
  let sheets: Sheet[] = base.slides.map((s) => ({
    file: s.file,
    slide: s.anchor,
    entries: (base.files[s.file] ?? "").replace(/\n$/u, "").split("\n").map((text, k) => {
      const laid = at.get(`${s.file}:${k}`);
      return laid === undefined ? { text } : { text, laid };
    }),
  }));

  /** The files of new and moved slides, named so that they sort after the slide they go after. */
  let made = 0;
  const nameAfter = (sheet: Sheet | null): string => {
    const first = base.slides[0]?.file ?? "slides/01-a.md";
    const stem = sheet === null ? first.replace(/\d+.*$/u, (n) => `${"0".repeat(/^\d+/u.exec(n)?.[0].length ?? 2)}`) : sheet.file.replace(/\.md$/u, "");
    return `${stem}z${String(++made).padStart(4, "0")}.md`;
  };

  /** A slide that goes elsewhere is of the section it goes into: that of the slide it goes after, or of the first. */
  const intoSection = (head: Entry | undefined, after: Sheet | null): void => {
    if (head === undefined) return;
    const section = / · section "(?:[^"\\]|\\.)*"/u;
    const beside = after?.entries[0]?.text ?? base.files[base.slides[0]?.file ?? ""]?.split("\n")[0] ?? "";
    const its = section.exec(beside)?.[0] ?? "";
    const text = head.text.replace(section, "");
    const at = / · layout "(?:[^"\\]|\\.)*"/u.exec(text);
    head.text = at === null ? text : `${text.slice(0, at.index + at[0].length)}${its}${text.slice(at.index + at[0].length)}`;
  };

  const make = (edit: number, given: DeckEdit, among: () => readonly Sheet[], isCopy: boolean): void => {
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
    const once = (what: string, name: string): void => {
      const key = `${isCopy ? `${edit}:` : ""}${what}`;
      if (taken.has(key)) throw new Unmade("line_named_twice", `Another edit changes the line ${name} already.`);
      taken.set(key, edit);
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
      while (to < sheet.entries.length && sheet.entries[to]?.laid === undefined && sheet.entries[to]?.edit !== undefined) to++;
      sheet.entries.splice(to, 0, ...texts.map((text) => ({ text, edit })));
    };
    const linesIn = (text: unknown): string[] => {
      if (typeof text !== "string") throw new Unmade("edit_unread", "`text` is a string.");
      const texts = text.replace(/\r\n?/gu, "\n").split("\n");
      if (texts.some((t) => NO_WORDS.test(t))) throw new Unmade("text_unread", "A text holds a line as `read` gives it: no {name} of a line before it, and no line that starts with ⚑.");
      return texts;
    };
    const slidesAfter = (sheet: Sheet | null, texts: readonly string[]): void => {
      const heads = texts.flatMap((t, k) => (SLIDE.test(t) ? [k] : []));
      heads.forEach((k, i) => {
        const own = texts.slice(k, heads[i + 1]).filter((t) => t.trim() !== "");
        sheets.push({ file: nameAfter(sheet), slide: null, entries: own.map((text) => ({ text, edit })), edit });
      });
    };
    /** `texts` after line `l`: slides, boxes, rows or paragraphs, as what they begin with says. */
    const after = (l: Laid, texts: readonly string[]): void => {
      const news = texts.filter((t) => t.trim() !== "");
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
      if (words === l.words) return;
      const given = words.replace(/\r\n?/gu, "\n").split("\n");
      const said = given.map(plain);
      const first = given[0] ?? "";
      const own = sheet.entries.slice(k + 1, endOf(sheet, k)).filter((e) => e.laid?.kind === "paragraph" && e.laid.under === l.line);
      if (l.kind === "paragraph") {
        entry.text = asLine(l, `${l.mark}${reworded(l.text.slice(l.mark.length), first)}`);
        entry.edit = edit;
        return put(sheet, k + 1, said.slice(1).map((t) => `${l.pad}${l.mark}${t}`));
      }
      if (l.kind === "alt") {
        entry.text = `${l.pad}${/^alt(?: title)?:/u.exec(l.text)?.[0] ?? "alt:"} ${said.join("↵")}`;
        entry.edit = edit;
        return;
      }
      const has = l.kind === "box" && wordsOf(l.text) !== null;
      if (l.kind !== "notes" && !has && own.length === 0) throw new Unmade("no_words", `The line ${l.line} has no words of its own to change.`);
      if (has && own.length === 0) {
        entry.text = asLine(l, withWords(l.text, reworded(wordsOf(l.text) ?? "", first)));
        entry.edit = edit;
        return put(sheet, k + 1, said.slice(1).map((t) => `${" ".repeat(indentOf(entry.text) + 2)}${t}`));
      }
      // A paragraph whose words stay keeps its marks; one that stands for another keeps its bullet and level.
      const at = given.length === 1 && given[0] === "" ? [] : paired(own.map((e) => e.laid?.words ?? ""), given);
      let last = own.at(-1);
      let to = k + 1;
      at.forEach((i, j) => {
        const e = i === null ? undefined : own[i];
        if (e?.laid !== undefined) {
          if (e.laid.words !== given[j]) Object.assign(e, { text: asLine(e.laid, `${e.laid.mark}${reworded(e.laid.text.slice(e.laid.mark.length), given[j] ?? "")}`), edit });
          to = sheet.entries.indexOf(e) + 1;
          last = e;
          return;
        }
        const like = last?.laid;
        sheet.entries.splice(to++, 0, { text: like === undefined ? `  ${said[j] ?? ""}` : `${like.pad}${like.mark}${said[j] ?? ""}`, edit });
      });
      own.forEach((e, i) => {
        if (!at.includes(i)) drop(sheet.entries, sheet.entries.indexOf(e), 1, edit);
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
      if (own === undefined) sheet.entries.splice(k + 1, 0, { text, edit });
      else Object.assign(own, { text, edit });
    };

    if ("line" in given && "text" in given) {
      const l = lineOf(given.line);
      const [first = "", ...more] = linesIn(given.text);
      once(l.line, given.line);
      const { sheet, k } = find(l);
      const entry = sheet.entries[k];
      if (entry === undefined) return;
      if (l.kind === "slide") {
        if (!SLIDE.test(first)) throw new Unmade("text_unread", "A slide's own line begins with `# slide`, as `read` gives it.");
        const layout = / · layout "/u.test(first) ? "" : (/ · layout "(?:[^"\\]|\\.)*"/u.exec(l.text)?.[0] ?? "");
        entry.text = entry.text.replace(/^(# \{[a-z0-9]+\} slide \d+).*$/u, (_, head: string) => `${head}${layout}${first.replace(SLIDE, "")}`);
      } else if (l.kind === "box") entry.text = asLine(l, filledIn(l.text, first));
      else if (l.kind === "row") {
        if (!isRow(first)) throw new Unmade("text_unread", "A row's line is `| a | b |`, as `read` gives it.");
        entry.text = `${l.pad}${rowOf(l, cellsIn(first))}`;
      } else if (l.kind === "chart") entry.text = `${l.pad}${withAsks(l.text, first)}`;
      else if (l.kind !== "notes") entry.text = asLine(l, first);
      entry.edit = edit;
      if (more.some((t) => t.trim() !== "")) after(l, more);
      return;
    }
    if ("line" in given && "words" in given) {
      if (typeof given.words !== "string") throw new Unmade("edit_unread", "`words` is a string.");
      once(lineOf(given.line).line, given.line);
      return reword(lineOf(given.line), given.words);
    }
    if ("line" in given && "box" in given) {
      const l = lineOf(given.line);
      const [x, y, w, h] = given.box;
      if (![x, y, w, h].every((n) => Number.isFinite(n)) || w < 0 || h < 0) throw new Unmade("edit_unread", "`box` is [x, y, width, height] in points.");
      if (l.box === null) throw new Unmade("no_box", `The line ${l.line} has no place of its own: name a box.`);
      once(`${l.line}:box`, given.line);
      const { sheet, k } = find(l);
      const entry = sheet.entries[k];
      if (entry !== undefined) Object.assign(entry, { text: entry.text.replace(/ · x \S+ y \S+ w [\d.]+ h [\d.]+/u, () => ` · x ${inch(x)} y ${inch(y)} w ${inch(w)} h ${inch(h)}`), edit });
      return;
    }
    if ("after" in given && "text" in given) return after(lineOf(given.after), linesIn(given.text));
    if ("remove" in given) {
      const l = lineOf(given.remove);
      once(l.line, given.remove);
      const { sheet, k } = find(l);
      if (l.kind === "slide") {
        sheets = sheets.filter((s) => s !== sheet);
        return drop(sheet.entries, 0, sheet.entries.length, edit);
      }
      if (l.kind === "alt") return void Object.assign(sheet.entries[k] ?? {}, { text: `${l.pad}${/^alt(?: title)?:/u.exec(l.text)?.[0] ?? "alt:"} `, edit });
      const from = l.kind === "notes" ? k + 1 : k;
      return drop(sheet.entries, from, endOf(sheet, k) - from, edit);
    }
    if ("slide" in given) {
      const l = lineOf(given.slide);
      if (l.kind !== "slide") throw new Unmade("place_unfit", "`slide` names a slide's own line, the one that begins with `# slide`.");
      if (given.hidden === undefined && given.layout === undefined) throw new Unmade("edit_unread", "Give `hidden`, `layout` or both.");
      if (given.layout !== undefined && base.layouts[given.layout] === undefined) throw new Unmade("layout_unknown", `The deck has no layout ${JSON.stringify(given.layout)}: it has ${Object.keys(base.layouts).map((n) => JSON.stringify(n)).join(", ")}.`);
      once(`${l.line}:slide`, given.slide);
      const { sheet, k } = find(l);
      const head = sheet.entries[k];
      if (head === undefined) return;
      const [, start = "", rest = ""] = /^(# \{[a-z0-9]+\} slide \d+)(.*)$/u.exec(head.text) ?? [];
      const layout = / · layout "(?:[^"\\]|\\.)*"/u;
      const laid = given.layout === undefined ? rest : rest.replace(layout, () => ` · layout ${JSON.stringify(given.layout)}`);
      const shown = given.hidden === undefined ? laid : `${laid.replace(/ · hidden(?= · |$)/u, "")}${given.hidden ? " · hidden" : ""}`;
      Object.assign(head, { text: `${start}${shown}`, edit });
      return;
    }
    if ("move" in given) return moved(given, { lineOf, find, endOf, edit, once });
    if ("cell" in given) {
      const l = cellRows.get(given.cell);
      if (l === undefined) throw new Unmade("cell_unknown", `The file has no cell ${given.cell}.`);
      if (typeof given.value !== "string") throw new Unmade("edit_unread", "`value` is a string.");
      named.set(edit, l);
      once(`${given.cell}:cell`, l.line);
      const { sheet, k } = find(l);
      const entry = sheet.entries[k];
      const words = given.value.replace(/\r\n?/gu, "\n").split("\n").map((t) => cellText(markedText([{ t: "text", text: t, marks: [] }], []))).join(" ¶ ");
      if (entry !== undefined) Object.assign(entry, { text: entry.text.replace(new RegExp(`(\\| \\{${given.cell}\\} )(?:[^|\\\\]|\\\\.)*( (?=\\|))`, "u"), (_, a: string, b: string) => `${a}${words}${b}`), edit });
      return;
    }
    if ("columnAfter" in given || "removeColumn" in given) {
      const name = "columnAfter" in given ? given.columnAfter : given.removeColumn;
      const l = cellRows.get(name);
      if (l === undefined) throw new Unmade("cell_unknown", `The file has no cell ${name}.`);
      named.set(edit, l);
      const column = l.cells?.findIndex((c) => c.cell === name) ?? -1;
      const rows = lines.filter((r) => r.kind === "row" && r.under === l.under);
      if ("columnAfter" in given && (!Array.isArray(given.values) || given.values.length !== rows.length))
        throw new Unmade("values_unfit", `The table has ${rows.length} rows: give \`values\` a text for each, "" for an empty cell.`);
      rows.forEach((r, i) => {
        const { sheet, k } = find(r);
        const entry = sheet.entries[k];
        if (entry === undefined) return;
        const cells = entry.text.trim().replace(/^\| | \|$/gu, "").split(/ (?<!\\)\| /u);
        if ("columnAfter" in given) cells.splice(column + 1, 0, cellText(plain(given.values[i] ?? "")));
        else cells.splice(column, 1);
        Object.assign(entry, { text: `${l.pad}| ${cells.join(" | ")} |`, edit });
      });
      return;
    }
    if ("chart" in given) {
      const l = lineOf(given.chart);
      if (l.chart === undefined) throw new Unmade("no_chart", `The line ${l.line} is no chart's own line.`);
      if (l.chart.readOnly !== null) throw new Unmade("chart_fixed", `The chart's figures cannot be changed here: ${l.chart.readOnly}.`);
      once(`${l.line}:chart`, given.chart);
      const { sheet, k } = find(l);
      return figuresPut({ chart: l.chart, entries: sheet.entries, from: k + 1, to: endOf(sheet, k), edit }, given);
    }
    if ("picture" in given) {
      const l = lineOf(given.picture);
      if (!/^(?:.* · )?picture\b/u.test(pieceHeadOf(l.text).label)) throw new Unmade("no_picture", `The line ${l.line} is no picture's.`);
      once(`${l.line}:picture`, given.picture);
      const { sheet, k } = find(l);
      const entry = sheet.entries[k];
      if (entry === undefined) return;
      const isEmpty = !sheet.entries.some((e) => e.laid?.kind === "alt" && e.laid.under === l.line);
      if (isEmpty && (given.alt ?? "").trim() === "") throw new Unmade("alt_missing", `The place ${l.line} holds no picture yet, and a new one says what it shows, for people who cannot see it: give it as \`alt\`.`);
      Object.assign(entry, { text: withWords(entry.text, picture(given.bytes)), edit });
      if (given.alt !== undefined) altLine(sheet, k, given.alt);
      return;
    }
    if ("on" in given) {
      const l = lineOf(given.on);
      if (l.kind !== "slide") throw new Unmade("place_unfit", "`on` names a slide's own line, the one that begins with `# slide`.");
      const { sheet } = find(l);
      if (typeof given.alt !== "string" || given.alt.trim() === "") throw new Unmade("alt_missing", "A new picture says what it shows, for people who cannot see it: give it as `alt`.");
      const box = given.box === undefined ? "" : ` · x ${inch(given.box[0])} y ${inch(given.box[1])} w ${inch(given.box[2])} h ${inch(given.box[3])}`;
      const notes = sheet.entries.findIndex((e) => e.laid?.kind === "notes");
      return put(sheet, notes < 0 ? sheet.entries.length : notes, [`picture${box}: ${picture(given.bytes)}`, `  alt: ${oneLine(given.alt)}`]);
    }
    if ("like" in given) {
      if (isCopy) throw new Unmade("edit_unread", "The `edits` of a slide like another one hold no `like` of their own.");
      const l = lineOf(given.like);
      const to = given.after === null ? null : lineOf(given.after);
      if (l.kind !== "slide" || (to !== null && to.kind !== "slide")) throw new Unmade("place_unfit", "`like` and `after` name slides' own lines, those that begin with `# slide`.");
      const source = base.slides.find((s) => s.anchor === l.line);
      const own = (base.files[source?.file ?? ""] ?? "").replace(/\n$/u, "").split("\n");
      const before = to === null ? null : find(to).sheet;
      const copy: Sheet = {
        file: nameAfter(before),
        slide: null,
        entries: own.map((text, k) => {
          const laid = at.get(`${source?.file ?? ""}:${k}`);
          return { text, edit, ...(laid === undefined ? {} : { laid }) };
        }),
        edit,
      };
      intoSection(copy.entries[0], before);
      for (const e of given.edits ?? []) make(edit, e, () => [copy], true);
      sheets.push(copy);
      return;
    }
    throw new Unmade("edit_unread", FORMS);
  };

  interface Tools {
    readonly lineOf: (name: string) => Laid;
    readonly find: (l: Laid) => { readonly sheet: Sheet; readonly k: number };
    readonly endOf: (sheet: Sheet, k: number) => number;
    readonly once: (what: string, name: string) => void;
    readonly edit: number;
  }
  const moved = (given: Extract<DeckEdit, { move: string }>, { lineOf, find, endOf, once, edit }: Tools): void => {
    const l = lineOf(given.move);
    if ("section" in given && l.kind !== "slide") throw new Unmade("place_unfit", "Only a slide goes into a section.");
    const last = "section" in given ? base.slides.findLast((s) => s.section === given.section && s.anchor !== l.line) : undefined;
    if ("section" in given && last === undefined) throw new Unmade("section_unknown", `The deck has no section ${JSON.stringify(given.section)} with another slide in it: \`section "…"\` on a slide's own line names a new one.`);
    const target = "section" in given ? (last?.anchor ?? null) : "after" in given ? given.after : given.under;
    const to = target === null ? null : lineOf(target);
    const isUnder = "under" in given;
    once(`${l.line}:move`, given.move);
    if (to === l) throw new Unmade("place_unfit", "A line does not go after itself.");
    if (l.kind === "slide") {
      if (to !== null && to.kind !== "slide") throw new Unmade("place_unfit", "A slide goes after a slide's own line, the one that begins with `# slide`, or first with `under: null`.");
      const { sheet } = find(l);
      const before = to === null ? null : find(to).sheet;
      sheet.file = nameAfter(before);
      sheet.edit = edit;
      const head = sheet.entries[0];
      if (head !== undefined) head.edit = edit;
      intoSection(head, before);
      return;
    }
    if (to === null) throw new Unmade("place_unfit", "Only a slide goes first of all: name the line this one goes under.");
    const isBox = l.kind === "box";
    const fits = isBox ? to.part === "slide" && (to.kind === "box" || to.kind === "slide") : l.kind === "row" ? to.kind === "row" || (isUnder && to.kind === "box") : l.kind === "paragraph" && (to.kind === "paragraph" || to.kind === "box" || to.kind === "notes");
    if (!fits) throw new Unmade("place_unfit", `The line ${l.line} does not go ${isUnder ? "under" : "after"} ${to.line}: a box goes after a box or under a slide, a paragraph after a paragraph or under a box, a row after a row or under a table.`);
    const from = find(l);
    const end = endOf(from.sheet, from.k);
    const block = from.sheet.entries.slice(from.k, end);
    const goal = find(to);
    if (block.some((e) => e.laid === to)) throw new Unmade("place_unfit", "A line does not go under itself.");
    from.sheet.entries.splice(from.k, end - from.k);
    const k = goal.sheet.entries.findIndex((e) => e.laid === to);
    const toPad = indentOf(goal.sheet.entries[k]?.text ?? "");
    // Under a slide a box goes first, behind all others; under a box a line goes in one level.
    const inner = to.kind === "slide" ? 0 : isUnder || (l.kind === "paragraph" && to.kind !== "paragraph") ? toPad + 2 : l.kind === "paragraph" ? to.pad.length : toPad;
    const ownBase = l.kind === "paragraph" ? l.pad.length : indentOf(block[0]?.text ?? "");
    const shifted = block.map((e): Entry => ({ ...e, text: `${" ".repeat(Math.max(0, indentOf(e.text) - ownBase + inner))}${e.text.trimStart()}`, edit }));
    const notes = goal.sheet.entries.findIndex((e) => e.laid?.kind === "notes");
    const place = to.kind === "slide" ? (isUnder ? 1 : notes < 0 ? goal.sheet.entries.length : notes) : isUnder ? k + 1 : endOf(goal.sheet, k);
    goal.sheet.entries.splice(place, 0, ...shifted);
  };

  for (const [edit, given] of edits)
    try {
      if (typeof given !== "object" || given === null) throw new Unmade("edit_unread", FORMS);
      make(edit, given, () => sheets, false);
    } catch (e) {
      if (!(e instanceof Unmade)) throw e;
      refused.push({ edit, code: e.code, said: e.message });
    }

  const files = new Map<string, string>(Object.entries(base.files).filter(([f]) => !f.startsWith("slides/")));
  const from = new Map<string, (number | undefined)[]>();
  for (const s of sheets) {
    files.set(s.file, `${s.entries.map((e) => e.text).join("\n")}\n`);
    from.set(s.file, s.entries.map((e) => e.edit));
  }
  return { files, from, refused, pictures, gone, named, sheetEdit: (file) => sheets.find((s) => s.file === file)?.edit };
}

/** A chart's line with how its series is drawn, `· colour accent1`, where the line typed in its place leaves that out. */
function withAsks(was: string, typed: string): string {
  if (!/^series "/u.test(was) || !/^series "/u.test(typed)) return typed;
  const asks = (t: string): string[] => t.split(" · ").filter((x) => /^(?:colour |as |on |data labels)/u.test(x));
  const word = (x: string): string => x.split(" ")[0] ?? "";
  const own = asks(typed).map(word);
  return [typed, ...asks(was).filter((x) => !own.includes(word(x)))].join(" · ");
}

const FORMS =
  "An edit is one of { line, text }, { line, words }, { line, box }, { after, text }, { remove }, { move, after }, { move, under }, { move, section }, { slide, hidden, layout }, { cell, value }, { columnAfter, values }, { removeColumn }, { chart, title, categories, series }, { picture, bytes }, { on, bytes, alt } and { like, after, edits }.";
