// One line of a folder file read into its form and content. The renderer escapes by this reading too (render/lines.ts).
import type { InlineToken } from "@agentic-office/contracts";
import {
  ANCHOR_ALPHABET,
  nearestIssued,
  type AnchorId,
  type RowHeight,
} from "@agentic-office/types";
import {
  atomEnd,
  bracketEnd,
  breaksOf,
  ESCAPABLE,
  heightForm,
  isFaceWord,
  isLangWord,
  isParaLookWord,
  langForm,
  PARA_LOOK_FORMS,
  PARAGRAPH_BREAK,
  paragraphsOf,
  parseInline,
  tokensMatchText,
  unreadLangWord,
  unreadHeightWord,
  unreadParaWord,
} from "@agentic-office/contracts/marks";
import type { CellForm } from "@agentic-office/contracts/folder";
import { isSpaceWord } from "../diff/own-look.ts";
import { ALIGNS, spacingWord } from "../diff/styles.ts";
import { inLanguage } from "./language.ts";
import { cellLead, leadWords, lineLead, tableWords } from "./lead.ts";
import { NESTED, nestedRead } from "./nested.ts";
import { rowLead, withHeight } from "./table-words.ts";

export interface Marker {
  readonly m: "heading" | "item";
  /** A heading's outline level, or an item's level counted from 1, where the projection's list.level counts from 0. */
  readonly level: number;
}
export type Content =
  | {
      readonly k: "block";
      readonly meta: readonly string[];
      readonly marker: Marker | null;
      readonly label: string | null;
      readonly text: readonly InlineToken[];
    }
  | {
      readonly k: "row";
      readonly cells: readonly (readonly (readonly InlineToken[])[])[];
      /** Each cell paragraph's {anchor}, null where it has none. */
      readonly ids?: readonly (readonly (AnchorId | null)[])[];
      /** Each cell paragraph's own look words, its [ ]. */
      readonly looks?: readonly (readonly (readonly string[])[])[];
      /** Each place's fill, upper-case hex or "none", null where its [ ] gives none; absent where none does. */
      readonly fills?: readonly (string | null)[];
      /** Each place that is ⟨merged above⟩; absent where none is. */
      readonly above?: readonly boolean[];
      /** Each cell paragraph's tag, marker, label and like, null for none; absent where none has one. */
      readonly forms?: readonly (readonly (CellForm | null)[])[];
      /** Indented: a row of a table in the cell of the row above it. */
      readonly nested?: true;
      /** Its height, as its [height …] before its first "|" writes it (table-words.ts). */
      readonly height?: RowHeight;
    }
  | {
      readonly k: "fixed";
      readonly raw: string;
      readonly meta?: readonly string[];
      /** Indented: the line of a table in the cell of the row above it. */
      readonly nested?: true;
    };
export type LineForm =
  | { readonly k: "blank" }
  | { readonly k: "attach"; readonly raw: string }
  | { readonly k: "more"; readonly anchor: AnchorId; readonly rest: string }
  | { readonly k: "line"; readonly anchor: AnchorId | "new"; readonly content: string };
export interface Slip {
  readonly code: "line_unparsed" | "anchor_unknown" | "markup_unclosed";
  readonly said: string;
  readonly instead: string | null;
}

const ANCHOR = /^\{([0-9a-z]{6})\}/u;
/** Spaces or tabs before a line's anchor: no part of the line, as a list's level or a table's indent goes after it. */
const BEFORE_ANCHOR = /^[ \t]+(?=\{(?:[0-9a-z]{6}|\+)\})/u;
const ATTEMPT = /^\{([0-9A-Za-z]{1,12})\}/u;
const BARE = /^([0-9a-z]{6})(?= |$)/u;
/** An anchor after a line's markers and tags, where it does not go. */
const INNER = /^((?:(?: {2})*- |#{1,9} |\[[^\]]*\] )+)\{([0-9a-z]{6})\}(?: |$)/u;
const isAnchor = (s: string): s is AnchorId =>
  s.split("").every((c) => ANCHOR_ALPHABET.includes(c));

/** What a physical line is, before its content is read. `issued`: the anchors the file had when it was written. */
export function lineForm(
  raw: string,
  issued: ReadonlySet<AnchorId>,
): { readonly form: LineForm | null; readonly slip: Slip | null; readonly braces: boolean } {
  const line = raw.replace(/\r$/u, "").replace(BEFORE_ANCHOR, "");
  if (line.trim() === "") return { form: { k: "blank" }, slip: null, braces: false };
  const attach = /^\s*↳ ?(.*)$/u.exec(line);
  if (attach !== null)
    return { form: { k: "attach", raw: attach[1] ?? "" }, slip: null, braces: false };
  if (line.startsWith("{+}")) {
    const content = line.slice(3).replace(/^ /u, "");
    return { form: { k: "line", anchor: "new", content }, slip: null, braces: true };
  }
  const anchored = ANCHOR.exec(line);
  if (anchored !== null && isAnchor(anchored[1] ?? ""))
    return anchoredLine(line, anchored[1] as AnchorId);
  const attempt = ATTEMPT.exec(line);
  if (attempt !== null)
    return { form: null, slip: unknownAnchor(line, attempt, issued), braces: false };
  const bare = BARE.exec(line);
  if (bare !== null && issued.has(bare[1] as AnchorId)) {
    const content = line.slice(7);
    return { form: { k: "line", anchor: bare[1] as AnchorId, content }, slip: null, braces: true };
  }
  // A model that makes a line a list item or tags it often writes `- {anchor} text`: that is the anchored line.
  const inner = INNER.exec(line);
  if (inner !== null && issued.has(inner[2] as AnchorId)) {
    const content = `${inner[1] ?? ""}${line.slice(inner[0].length)}`;
    return {
      form: { k: "line", anchor: inner[2] as AnchorId, content },
      slip: null,
      braces: false,
    };
  }
  return { form: { k: "line", anchor: "new", content: line }, slip: null, braces: false };
}

function anchoredLine(
  line: string,
  anchor: AnchorId,
): { readonly form: LineForm | null; readonly slip: Slip | null; readonly braces: boolean } {
  const after = line.slice(8);
  if (after.startsWith("+ ") || after === "+")
    return { form: { k: "more", anchor, rest: after.slice(2) }, slip: null, braces: false };
  if (after === "" || after.startsWith(" "))
    return { form: { k: "line", anchor, content: after.slice(1) }, slip: null, braces: false };
  const fix = after.startsWith("+") ? `{${anchor}}+ ${after.slice(1)}` : `{${anchor}} ${after}`;
  const said = `A space must follow {${anchor}}.`;
  return { form: null, slip: { code: "line_unparsed", said, instead: fix }, braces: false };
}

function unknownAnchor(line: string, m: RegExpExecArray, issued: ReadonlySet<AnchorId>): Slip {
  const given = (m[1] ?? "").toLowerCase();
  const near = nearestIssued(given, issued, 1)[0];
  return {
    code: "anchor_unknown",
    said: `{${m[1] ?? ""}} is not an anchor of this file.`,
    instead: near === undefined ? null : `{${near}}${line.slice(m[0].length)}`,
  };
}

/** Splits on `sep` outside escapes and atoms. */
export function splitOutside(text: string, sep: string): string[] {
  const out: string[] = [];
  let from = 0;
  let i = 0;
  while (i < text.length) {
    if (text[i] === "\\" && ESCAPABLE.has(text[i + 1] ?? "")) i += 2;
    else if (text[i] === "⟦") i = Math.max(i + 1, atomEnd(text, i));
    else if (text.startsWith(sep, i)) {
      out.push(text.slice(from, i));
      i += sep.length;
      from = i;
    } else i++;
  }
  out.push(text.slice(from));
  return out;
}

const HEADING = /^(#{1,9})(?: |$)/u;
const ITEM = /^((?: {2})*)-(?: |$)/u;
const LABEL = /^⟨([^⟩]*)⟩ ?/u;
const MERGED = "⟨merged⟩";
/** A cell that continues the vertical merge of the cell above it (render/lines.ts); typed, it joins that merge. */
export const MERGED_ABOVE = "⟨merged above⟩";
/** A cell's own fill in its [ ], as styles.md words a fill; "none" takes it off. */
const FILL_WORD = /^shaded ([0-9A-Fa-f]{6}|none)$/u;

const PART_ANCHOR = /^\{([0-9a-z]{6})\}(?: |$)/u;

interface Head {
  readonly id: AnchorId | null;
  readonly look: readonly string[];
  /** A fill word's value, upper-case hex or "none"; null where the [ ] has none. */
  readonly fill: string | null;
  /** The [ ]'s style tag, as a block line's (diff/block.ts tagOf), and the line its [like {anchor}] names. */
  readonly tag: string | null;
  readonly like: AnchorId | null;
  /** The language its [lang es-ES] says its words are in. */
  readonly lang: string | null;
  readonly rest: string;
}

/** A leading {anchor} of `h.rest` read onto `h`, where it has none yet. */
function anchorHead(h: Head): Head {
  const anchor = h.id === null ? PART_ANCHOR.exec(h.rest) : null;
  if (anchor === null || !isAnchor(anchor[1] ?? "")) return h;
  return { ...h, id: anchor[1] as AnchorId, rest: h.rest.slice(anchor[0].length) };
}

/** An alignment word, as a cell paragraph's [ ] takes it: "centered", "right-aligned" or "justified". */
const isAlignWord = (w: string): boolean => Object.hasOwn(ALIGNS, w);

/** A word that starts as an indent, tab stops, a height or a language does, in no form a save reads. */
const unread = (w: string): boolean =>
  unreadParaWord(w) || unreadHeightWord(w) || unreadLangWord(w);

const CELL_LIKE = /^like \{([0-9a-z]{6})\}$/u;
const isLookWord = (w: string): boolean =>
  isParaLookWord(w) || isAlignWord(w) || isSpaceWord(w) || FILL_WORD.test(w);
/** A word a cell's [ ] reads as its paragraph's style: none of a look, a face, spacing, a fact or a like. */
const isTagWord = (w: string): boolean =>
  w !== "" &&
  !isLookWord(w) &&
  !CELL_LIKE.test(w) &&
  !isFaceWord(w) &&
  !spacingWord(w, {}) &&
  !unread(w) &&
  w !== "all hidden" &&
  w !== "other formatting";

/**
 * Leading [look words] of `h.rest` read onto `h`, where it has none yet and every word is an indent, tab, alignment or
 * space word, a cell's fill, its words' language, a [like {anchor}], or at most one style tag.
 */
function lookHead(h: Head): Head {
  const look = h.look.length === 0 && h.fill === null ? cellLead(h.rest) : null;
  const words = look === null ? [] : leadWords(look[1] ?? "");
  const others = words.filter((w) => !isLookWord(w) && !CELL_LIKE.test(w) && !isLangWord(w));
  if (look === null || others.length > 1 || !others.every(isTagWord)) return h;
  const fill = words.flatMap((w) => FILL_WORD.exec(w)?.[1] ?? []).at(-1) ?? null;
  const like = words.flatMap((w) => CELL_LIKE.exec(w)?.[1] ?? []).at(-1) ?? null;
  return {
    ...h,
    look: words.filter((w) => isLookWord(w) && !FILL_WORD.test(w)),
    fill: fill === null || fill === "none" ? fill : fill.toUpperCase(),
    tag: others[0] ?? null,
    like: like === null || !isAnchor(like) ? null : like,
    lang: words.filter(isLangWord).at(-1)?.slice("lang ".length) ?? null,
    rest: h.rest.slice(look[0].length),
  };
}

const headless = (part: string): Head =>
  anchorHead({ id: null, look: [], fill: null, tag: null, like: null, lang: null, rest: part });

/** A cell paragraph's leading {anchor} and [look words], in either order, and the text after them. */
const partHead = (part: string): Head => anchorHead(lookHead(headless(part)));

/** A cell paragraph's marker: as a block line's, but always before words, so a lone "-" or "#" stays words. */
const CELL_HEADING = /^(#{1,9}) (?=\S)/u;
const CELL_ITEM = /^((?: {2})*)- (?=\S)/u;

/** A cell paragraph's form after its head: its marker and ⟨label⟩, and the words after them. */
function partForm(head: Head): { readonly form: CellForm | null; readonly rest: string } {
  const heading = CELL_HEADING.exec(head.rest);
  const item = heading === null ? CELL_ITEM.exec(head.rest) : null;
  const marker: Marker | null =
    heading !== null
      ? { m: "heading", level: heading[1]?.length ?? 1 }
      : item !== null
        ? { m: "item", level: (item[1]?.length ?? 0) / 2 + 1 }
        : null;
  let rest = head.rest.slice((heading ?? item)?.[0].length ?? 0);
  const label = marker === null ? null : LABEL.exec(rest);
  if (label !== null) rest = rest.slice(label[0].length);
  const form: CellForm = {
    ...(head.tag === null ? {} : { tag: head.tag }),
    ...(marker === null ? {} : { marker }),
    ...(label === null ? {} : { label: label[1] ?? "" }),
    ...(head.like === null ? {} : { like: head.like }),
  };
  return { form: Object.keys(form).length === 0 ? null : form, rest };
}

/** A cell's part whose first words open a span that a later part closes, as [One ¶ Two]{…}, or null. */
function cutSpan(part: string, later: readonly string[]): Head | null {
  const head = headless(part);
  if (!head.rest.startsWith("[") || bracketEnd(head.rest, 0) >= 0) return null;
  const whole = [head.rest, ...later].join("¶");
  const end = bracketEnd(whole, 0);
  return end > 0 && whole[end + 1] === "{" ? head : null;
}

/** A part's form, its marker also where it stands inside a span that a later part closes: [- One ¶ - Two]{…}. */
function formIn(span: Head): ReturnType<typeof partForm> {
  const { form, rest } = partForm({ ...span, rest: span.rest.slice(1) });
  return { form, rest: `[${rest}` };
}

interface Cell {
  readonly paras: InlineToken[][];
  readonly ids: (AnchorId | null)[];
  readonly looks: (readonly string[])[];
  readonly forms: (CellForm | null)[];
  /** The cell's fill its first paragraph's [ ] gives, as Head.fill. */
  readonly fill: string | null;
  /** ⟨merged above⟩: the cell continues the vertical merge of the cell above it. */
  readonly above: boolean;
  readonly unclosed: string | null;
  readonly badLook: string | null;
  readonly looseLook: string | null;
  /** A cell paragraph's leading [ ] of look words it takes no part of, such as [top rule]. */
  readonly cellLook: string | null;
  /** A word of a cell paragraph's leading [ ] that names an indent, tab stops or a language in no form a save reads. */
  readonly unread: string | null;
  /** A fill where a cell takes none: on a paragraph after its cell's first, or on ⟨merged above⟩. */
  readonly strayFill: boolean;
}

/**
 * The words of a cell paragraph's leading [ ] when they hold look words a cell paragraph does not take, beside face
 * words or none; else null, and a [ ] of other words is the cell's text.
 */
function cellLookOf(rest: string): string | null {
  const look = cellLead(rest);
  const words = look === null ? [] : leadWords(look[1] ?? "");
  const some = words.some(
    (w) => (spacingWord(w, {}) && !FILL_WORD.test(w) && !isAlignWord(w)) || isFaceWord(w),
  );
  // A style tag may stand beside them, as on a block line: the [ ] is still no words of the cell.
  const others = words.filter((w) => !spacingWord(w, {}) && !isParaLookWord(w) && !isFaceWord(w));
  return some && others.length <= 1 && others.every(isTagWord) ? (look?.[1] ?? null) : null;
}

const EMPTY: Cell = {
  paras: [],
  ids: [],
  looks: [],
  forms: [],
  fill: null,
  above: false,
  unclosed: null,
  badLook: null,
  looseLook: null,
  cellLook: null,
  unread: null,
  strayFill: false,
};

/** One cell's text: its paragraphs, each bare ¶ with a space on either side a break, or none under a merge. */
function cellOf(text: string): Cell {
  if (text === MERGED) return EMPTY;
  const merged = partHead(text);
  if (merged.id === null && merged.rest === MERGED_ABOVE)
    return { ...EMPTY, above: true, strayFill: merged.fill !== null };
  let cellLook: string | null = null;
  let odd: string | null = null;
  let fill: string | null = null;
  let strayFill = false;
  const parts = splitOutside(text, "¶");
  const ids: (AnchorId | null)[] = [];
  const looks: (readonly string[])[] = [];
  const forms: (CellForm | null)[] = [];
  const langs: (string | null)[] = [];
  const words = parts.map((p, i) => {
    const from = i > 0 && p.startsWith(" ") ? 1 : 0;
    const to = i < parts.length - 1 && p.endsWith(" ") ? p.length - 1 : p.length;
    const part = p.slice(from, Math.max(from, to));
    const span = cutSpan(part, parts.slice(i + 1));
    const head = span ?? partHead(part);
    const { form, rest } = span === null ? partForm(head) : formIn(span);
    ids.push(head.id);
    looks.push(head.look);
    langs.push(head.lang);
    forms.push(form);
    if (i === 0) fill = head.fill;
    else strayFill ||= head.fill !== null;
    if (span === null) {
      cellLook ??= cellLookOf(rest);
      const lead = cellLead(rest)?.[1]?.split(" · ") ?? [];
      odd ??= lead.find(unread) ?? null;
    }
    return rest;
  });
  // Read as one text, so a span or a mark opened in one paragraph and closed in a later one is on each between them.
  const read = parseInline(words.join(PARAGRAPH_BREAK), true);
  // The language at the cell's head is that of each of its paragraphs, but one that says its own.
  const paras = paragraphsOf(read.tokens).map((p, i) => inLanguage(p, langs[i] ?? langs[0] ?? null));
  const shown = { paras, ids, looks, forms, fill, above: false };
  const { unclosed, badLook = null, looseLook = null } = read;
  return { ...shown, unclosed, badLook, looseLook, cellLook, unread: odd, strayFill };
}

function rowContent(content: string): {
  readonly content: Content | null;
  readonly slip: Slip | null;
} {
  // "| |" is an empty cell, as the folder's refusals write it: its one space serves both separators, so "| |" is a
  // row of one empty cell and "| | |" of two.
  const spaced = content.replace(/(?<!\\)\|(?= \|)/gu, "| ");
  if (!(spaced.length >= 4 && spaced.endsWith(" |"))) {
    const fixed = content.endsWith("|") ? `${content.slice(0, -1).trimEnd()} |` : `${content} |`;
    const said = "A row line ends with ' |'.";
    return { content: null, slip: { code: "line_unparsed", said, instead: fixed } };
  }
  const cells = splitOutside(spaced.slice(2, -2), " | ").map(cellOf);
  const open = cells.find((c) => c.unclosed !== null)?.unclosed ?? null;
  const bad = cells.find((c) => c.badLook !== null)?.badLook ?? null;
  const loose = cells.find((c) => c.looseLook !== null)?.looseLook ?? null;
  const cellLook = cells.find((c) => c.cellLook !== null)?.cellLook ?? null;
  const unread = cells.find((c) => c.unread !== null)?.unread ?? null;
  const fills = cells.map((c) => c.fill);
  const above = cells.map((c) => c.above);
  const formed = cells.some((c) => c.forms.some((f) => f !== null));
  return {
    content: {
      k: "row",
      cells: cells.map((c) => c.paras),
      ids: cells.map((c) => c.ids),
      looks: cells.map((c) => c.looks),
      ...(fills.some((f) => f !== null) ? { fills } : {}),
      ...(above.some((a) => a) ? { above } : {}),
      ...(formed ? { forms: cells.map((c) => c.forms) } : {}),
    },
    slip:
      open !== null
        ? unclosedSlip(open)
        : bad !== null
          ? lookSlip(bad)
          : loose !== null
            ? looseSlip(loose)
            : unread !== null
              ? paraSlip(unread)
              : cells.some((c) => c.strayFill)
                ? FILL_SLIP
                : cellLook === null
                  ? null
                  : cellLookSlip(cellLook),
  };
}

/** Look words in a cell's [ ] that a cell paragraph does not take: refused, not written into the cell as text. */
function cellLookSlip(words: string): Slip {
  const all = words.split(" · ");
  const face = all.filter((w) => isFaceWord(w) && !spacingWord(w, {}));
  const every = all
    .filter((w) => !isAlignWord(w) && spacingWord(w, {}) && !face.includes(w))
    .map((w) => `cells ${w}`)
    .join(" · ");
  const faced =
    face.length === 0 ? "" : ` A face goes on the words it marks, as [words]{${face.join(" · ")}}.`;
  const spaced =
    every === ""
      ? ""
      : ` To space or rule every cell's paragraph, write [${every}] on the table's ⟦table⟧ line.`;
  return {
    code: "line_unparsed",
    said: `[${words}] in a cell is not written: a cell's [ ] takes its fill, as [shaded RRGGBB], and its paragraph's alignment, its space as [6 pt before · 6 pt after · line 1.15], indent and tab stops, and its words' language, as [lang es-ES].${faced}${spaced} Or write \\[ for the sign itself.`,
    instead: null,
  };
}

/** A fill where a cell takes none. */
const FILL_SLIP: Slip = {
  code: "line_unparsed",
  said: "A cell's fill goes in the [ ] before its first words, once; a cell ⟨merged above⟩ takes the fill of the cell its merge starts in.",
  instead: null,
};

/** A span whose braces hold a word that is no face word. */
function lookSlip(words: string): Slip {
  return {
    code: "line_unparsed",
    said: `{${words}} is not a look a save can set: write its words' font and size as <font> N pt, colour RRGGBB or colour auto, highlight yellow or highlight none, ${langForm(words)}, joined by " · ".`,
    instead: null,
  };
}

/** A look in { } that no [words] stand before, as where the [ is on another line or in another cell. */
function looseSlip(words: string): Slip {
  return {
    code: "line_unparsed",
    said: `{${words}} follows no [words]: a look goes on words as [words]{${words}}, the [ and the ] on one line and in one cell. Write \\{ for the sign itself.`,
    instead: null,
  };
}

/** A [ ] word that names an indent, tab stops or a language in no form a save reads, with the forms it reads. */
function paraSlip(word: string): Slip {
  const form = unreadLangWord(word)
    ? langForm(word)
    : unreadHeightWord(word)
      ? heightForm(word)
      : PARA_LOOK_FORMS;
  return {
    code: "line_unparsed",
    said: `[${word}] is not written: write ${form}.`,
    instead: null,
  };
}

function unclosedSlip(open: string): Slip {
  const write =
    open === "⟦" ? "\\⟦" : open === "⟨" ? "\\⟨" : open.startsWith("<") ? `\\${open}` : null;
  return {
    code: "markup_unclosed",
    said: `${open} is opened and never closed.${write === null ? "" : ` Write ${write} for the sign itself.`}`,
    instead: null,
  };
}

// A bare ¶ is the paragraph break, which the save cannot write inside a line: a split needs the read-back to take
// one line as two blocks.
const BREAK_SLIP: Slip = {
  code: "line_unparsed",
  said: "A bare ¶ is a paragraph break, and a line holds one paragraph: put the new paragraph on its own line, or write \\¶ for the sign itself.",
  instead: null,
};

/** A section break's line, its words after "·" how the next section starts. */
export const SECTION_LINE: RegExp = /^⟦section break(?: · ([^⟧]*))?⟧$/u;
/** The body's last line, which holds the last section's page setup and no block. */
export const END_LINE = "⟦end of the document⟧";

/** A new table's line, written above its rows with no anchor: ⟦table⟧, or with words, as ⟦table · 2 columns⟧. */
export const NEW_TABLE_LINE: RegExp = /^⟦table(?: · [^⟧]*)?⟧$/u;

/** A new table's line as an agent may type it, ⟦ table ⟧ or ⟦Table · 2 columns⟧, in the form NEW_TABLE_LINE reads. */
export const newTableForm = (s: string): string =>
  s.replace(/^⟦\s*table\s*(?=⟧| · )/iu, "⟦table");

/**
 * A fixed line's content, or null: an anchored object's line, a table's with its look in [ ] before it, a new
 * table's, and a section break's or the body's last line with its page setup in [ ], new or anchored.
 */
function fixedOf(content: string, anchored: boolean): Content | null {
  const meta = lineLead(content);
  const raw = meta === null ? content : content.slice(meta[0].length + 1);
  const words = meta === null ? {} : { meta: (meta[1] ?? "").split(" · ") };
  if (SECTION_LINE.test(raw) || (!anchored && raw === END_LINE))
    return { k: "fixed", raw, ...words };
  if (anchored && meta === null && isFixed(content)) return { k: "fixed", raw: content };
  if (!anchored) {
    const read = tableLook(content, (rest) => NEW_TABLE_LINE.test(newTableForm(rest)));
    return read?.k === "fixed" ? { ...read, raw: newTableForm(read.raw) } : read;
  }
  const old = (rest: string): boolean => rest.startsWith("⟦table · ") && isFixed(rest);
  return meta !== null ? tableLook(content, old) : null;
}

/**
 * A table's line with its look in [ ] before it, in one [ ] or several: a word written in a [ ] of its own before the
 * line's, as [kept on one page] before the [last rows kept] a save showed, is a word of the same look.
 */
function tableLook(content: string, table: (rest: string) => boolean): Content | null {
  const meta: string[] = [];
  let rest = content;
  for (let m = lineLead(rest); m !== null; m = lineLead(rest)) {
    meta.push(...tableWords(m[1] ?? ""));
    rest = rest.slice(m[0].length + 1);
  }
  return table(rest) ? { k: "fixed", raw: rest, meta } : null;
}

const isFixed = (content: string): boolean =>
  content.startsWith("⟦") &&
  atomEnd(content, 0) === content.length &&
  (/^⟦(?:table|section break) · |^⟦text box: ".*"⟧$|^⟦floating picture\b/su.test(content) || content.endsWith(" · kept as is⟧"));

/** The marker a block's text starts with, and what is left after it. */
function markerOf(text: string): { readonly marker: Marker | null; readonly rest: string } {
  const heading = HEADING.exec(text);
  if (heading !== null)
    return {
      marker: { m: "heading", level: heading[1]?.length ?? 1 },
      rest: text.slice(heading[0].length),
    };
  const item = ITEM.exec(text);
  if (item !== null)
    return {
      marker: { m: "item", level: (item[1]?.length ?? 0) / 2 + 1 },
      rest: text.slice(item[0].length),
    };
  return { marker: null, rest: text };
}

/** A [ ] after a line's marker whose every word is a look word, with the text after it; null where there is none. */
function lookAfterMarker(
  text: string,
): { readonly words: readonly string[]; readonly rest: string } | null {
  const m = lineLead(text);
  const words = leadWords(m?.[1] ?? "");
  const look = (w: string): boolean =>
    isParaLookWord(w) || isAlignWord(w) || isLangWord(w) || spacingWord(w, {});
  return m !== null && words.every(look) ? { words, rest: text.slice(m[0].length + 1) } : null;
}

/** A line's content after its anchor, or a new line's whole text: a block, a row, or for an anchored line a fixed line. */
export function readContent(
  content: string,
  anchored: boolean,
): { readonly content: Content | null; readonly slip: Slip | null } {
  const indent = NESTED.exec(content)?.[0].length ?? 0;
  const unindented = content.slice(indent);
  const nested =
    indent === 0 ? null : nestedRead(unindented, readContent(unindented, anchored));
  if (nested !== null) return nested;
  if (content.startsWith("| ")) return rowContent(content);
  const lead = rowLead(content);
  if (lead !== null)
    return lead.slip !== null ? lead : withHeight(rowContent(lead.rest), lead.height);
  const fixed = fixedOf(content, anchored);
  if (fixed !== null) {
    const odd = fixed.k === "fixed" ? fixed.meta?.find(unreadHeightWord) : undefined;
    return { content: fixed, slip: odd === undefined ? null : paraSlip(odd) };
  }
  const { meta, marker, label, rest } = blockLead(content);
  if (label === null && rest.startsWith("⟨") && !rest.includes("⟩"))
    return { content: null, slip: unclosedSlip("⟨") };
  const text = parseInline(breaksOf(rest), true);
  const odd = meta.find(unread);
  const slip = textSlip(text) ?? (odd === undefined ? null : paraSlip(odd));
  return { content: { k: "block", meta, marker, label, text: text.tokens }, slip };
}

/** A block line's [ ] words, marker and ⟨label⟩, and `rest`, its words after them. */
export function blockLead(content: string): {
  readonly meta: readonly string[];
  readonly marker: Marker | null;
  readonly label: string | null;
  readonly rest: string;
} {
  const meta = lineLead(content);
  const { marker, rest: afterMarker } = markerOf(
    meta === null ? content : content.slice(meta[0].length + 1),
  );
  // A model that gives a heading or an item a look often writes `# [lang es-ES] words`, or the [ ] after the item's
  // ⟨label⟩: that is the line's look, beside what a [ ] before the marker says.
  const afterMark = marker !== null ? lookAfterMarker(afterMarker) : null;
  let rest = afterMark === null ? afterMarker : afterMark.rest;
  const label = LABEL.exec(rest);
  if (label !== null) rest = rest.slice(label[0].length);
  const late =
    afterMark ?? (marker !== null && label !== null ? lookAfterMarker(rest) : null);
  if (late !== afterMark && late !== null) rest = late.rest;
  return {
    meta: [...(meta === null ? [] : leadWords(meta[1] ?? "")), ...(late?.words ?? [])],
    marker,
    label: label === null ? null : (label[1] ?? ""),
    rest,
  };
}

/**
 * A header-footer.md line: a [ ] written after its placement's, as [section 1 · header] [Header] words, holds words of
 * that [ ], as a body line's [ ] holds its style and look; the style a header's or footer's lines take (Header, Footer)
 * changes nothing and is read as no word. A sign typed as text is escaped, \[, so it starts no [ ].
 */
export function readPlaced(content: string, anchored: boolean): ReturnType<typeof readContent> {
  const words: string[] = [];
  let rest = content;
  for (let m = lineLead(rest); m !== null; m = lineLead(rest)) {
    words.push(...(m[1] ?? "").split(" · "));
    rest = rest.slice(m[0].length + 1);
  }
  const own = /footer/u.test(words[1] ?? "") ? "footer" : "header";
  const kept = words.filter((w, i) => i < 2 || w.toLowerCase() !== own);
  return readContent(kept.length === 0 ? content : `[${kept.join(" · ")}] ${rest}`, anchored);
}

/** What a line's words get wrong: a sign opened and never closed, a span's look no save sets, or a bare ¶. */
function textSlip(text: ReturnType<typeof parseInline>): Slip | null {
  if (text.unclosed !== null) return unclosedSlip(text.unclosed);
  if (text.badLook !== undefined) return lookSlip(text.badLook);
  if (text.looseLook !== undefined) return looseSlip(text.looseLook);
  return tokensMatchText(text.tokens).includes(PARAGRAPH_BREAK) ? BREAK_SLIP : null;
}
