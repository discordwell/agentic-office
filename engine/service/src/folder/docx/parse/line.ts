// One line of a folder file read into its form and content. The renderer escapes by this reading too (render/lines.ts).
import type { InlineToken } from "@agentic-office/contracts";
import {
  nearestIssued,
  type AnchorId,
  type RowHeight,
} from "@agentic-office/types";
import {
  asShown,
  atomEnd,
  breaksOf,
  heightForm,
  heightOf,
  isFaceWord,
  isLangWord,
  isParaLookWord,
  langForm,
  PARA_LOOK_FORMS,
  PARAGRAPH_BREAK,
  parseInline,
  remembering,
  tokensMatchText,
  unreadLangWord,
  unreadHeightWord,
} from "@agentic-office/contracts/marks";
import type { CellForm } from "@agentic-office/contracts/folder";
import { spacingWord } from "../diff/styles.ts";
import { formed } from "./attach.ts";
import { cellOf, isAlignWord, isAnchor, LABEL, splitOutside, unread } from "./cell.ts";
import { leadWords, lineLead, tableWords } from "./lead.ts";
import { NESTED, nestedRead } from "./nested.ts";
import { rowLead, withHeight } from "./table-words.ts";
import { inLook, isMarkWord, wordLook, type Styled } from "./word-look.ts";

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
/** A line's content as read, or the slip that stops it. */
export interface Read {
  readonly content: Content | null;
  readonly slip: Slip | null;
  /** What the line asks for that is left out while the rest of it is written, each as the receipt says it. */
  readonly left?: readonly string[];
}

const ANCHOR = /^\{([0-9a-z]{6})\}/u;
/** Spaces or tabs before a line's anchor: no part of the line, as a list's level or a table's indent goes after it. */
const BEFORE_ANCHOR = /^[ \t]+(?=\{(?:[0-9a-z]{6}|\+)\})/u;
const ATTEMPT = /^\{([0-9A-Za-z]{1,12})\}/u;
const BARE = /^([0-9a-z]{6})(?= |$)/u;
/** An anchor after a line's markers and tags, where it does not go. */
const INNER = /^((?:(?: {2})*- |#{1,9} |\[[^\]]*\] )+)\{([0-9a-z]{6})\}(?: |$)/u;

/** What a physical line is, before its content is read. `issued`: the anchors the file had when it was written. */
export function lineForm(
  raw: string,
  issued: ReadonlySet<AnchorId>,
): { readonly form: LineForm | null; readonly slip: Slip | null; readonly braces: boolean } {
  const line = raw.replace(/\r$/u, "").replace(BEFORE_ANCHOR, "");
  if (line.trim() === "") return { form: { k: "blank" }, slip: null, braces: false };
  const attach = /^\s*↳ ?(.*)$/u.exec(line);
  if (attach !== null)
    return { form: { k: "attach", raw: formed(attach[1] ?? "") }, slip: null, braces: false };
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

/** What to write for a new line that starts with a name in braces. */
export const noAnchor = (name: string): string =>
  `A new line has none: write its words alone, or \\{${name}} where they start with words in braces.`;

function unknownAnchor(line: string, m: RegExpExecArray, issued: ReadonlySet<AnchorId>): Slip {
  const given = (m[1] ?? "").toLowerCase();
  const near = nearestIssued(given, issued, 1)[0];
  return {
    code: "anchor_unknown",
    said: `{${m[1] ?? ""}} is not an anchor of this file.${near === undefined ? ` ${noAnchor(m[1] ?? "")}` : ""}`,
    instead: near === undefined ? null : `{${near}}${line.slice(m[0].length)}`,
  };
}

const HEADING = /^(#{1,9})(?: |$)/u;
const ITEM = /^((?: {2})*)-(?: |$)/u;
/** The texts of a row's cells, from its first "| " on; null for a line that ends as no row does. */
function cellTexts(content: string): string[] | null {
  // "| |" is an empty cell, as the folder's refusals write it: its one space serves both separators, so "| |" is a
  // row of one empty cell and "| | |" of two.
  const spaced = content.replace(/(?<!\\)\|(?= \|)/gu, "| ");
  return spaced.length >= 4 && spaced.endsWith(" |") ? splitOutside(spaced.slice(2, -2), " | ") : null;
}

const UNSTYLED: Styled = new Set();
/** A cell as read where no style has marks, and what its row's content takes of it and what its slips do, to compare. */
const cellRead = remembering((text) => {
  const cell = cellOf(text, UNSTYLED);
  const { paras, ids, looks, forms, fill, above, ...rest } = cell;
  return { cell, shows: asShown(JSON.stringify([paras, ids, looks, forms, fill, above])), rest: JSON.stringify(rest) };
});

/** Whether two rows, each from its first "| " on, read the same: cell by cell, since one long row has a hundred. */
export function sameRow(a: string, b: string): boolean {
  const [x, y] = [cellTexts(a), cellTexts(b)];
  if (x !== null && y !== null) {
    if (x.length !== y.length) return false;
    let alike = true;
    for (let k = 0; k < x.length; k++) {
      if (x[k] === y[k]) continue;
      const [p, q] = [cellRead(x[k] ?? ""), cellRead(y[k] ?? "")];
      if (p.shows !== q.shows) return false;
      alike &&= p.rest === q.rest;
    }
    if (alike) return true;
  }
  const [p, q] = [a, b].map((row) => asShown(JSON.stringify(rowContent(row, UNSTYLED))));
  return p === q;
}

function rowContent(content: string, styled: Styled): Read {
  const texts = cellTexts(content);
  if (texts === null) {
    const fixed = content.endsWith("|") ? `${content.slice(0, -1).trimEnd()} |` : `${content} |`;
    const said = "A row line ends with ' |'.";
    return { content: null, slip: { code: "line_unparsed", said, instead: fixed } };
  }
  const cells = texts.map((c) => (styled.size === 0 ? cellRead(c).cell : cellOf(c, styled)));
  const open = cells.find((c) => c.unclosed !== null)?.unclosed ?? null;
  const bad = cells.find((c) => c.badLook !== null)?.badLook ?? null;
  const loose = cells.find((c) => c.looseLook !== null)?.looseLook ?? null;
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
                : null,
    left: [...new Set(cells.flatMap((c) => c.left))],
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
    : unreadHeightWord(word) || heightOf(word, "rows") !== null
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
    isParaLookWord(w) || isAlignWord(w) || isLangWord(w) || isMarkWord(w) || spacingWord(w, {});
  return m !== null && words.every(look) ? { words, rest: text.slice(m[0].length + 1) } : null;
}

/**
 * A line's content after its anchor, or a new line's whole text: a block, a row, or for an anchored line a fixed line.
 * `styled`: the words bold, italic and underlined the file has for styles, which mark no words.
 */
export function readContent(
  content: string,
  anchored: boolean,
  styled: Styled = UNSTYLED,
): Read {
  const indent = NESTED.exec(content)?.[0].length ?? 0;
  const unindented = content.slice(indent);
  const nested =
    indent === 0 ? null : nestedRead(unindented, readContent(unindented, anchored, styled));
  if (nested !== null) return nested;
  if (content.startsWith("| ")) return rowContent(content, styled);
  const lead = rowLead(content);
  if (lead !== null)
    return lead.slip !== null ? lead : withHeight(rowContent(lead.rest, styled), lead.height);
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
  // On a line with no words, bold marks nothing: it stays in the [ ], for the save to refuse.
  const marks = text.tokens.length === 0 ? [] : meta.filter((w) => isMarkWord(w) && !styled.has(w));
  return {
    content: {
      k: "block",
      meta: meta.filter((w) => !marks.includes(w)),
      marker,
      label,
      text: inLook(text.tokens, wordLook(marks)),
    },
    slip,
  };
}

const anchoredRead = remembering((content) => readContent(content, true));
const newRead = remembering((content) => readContent(content, false));

/** readContent, what it read of a line kept for the next file that holds the line. */
export const readKept = (content: string, anchored: boolean, styled: Styled): Read =>
  styled.size > 0 ? readContent(content, anchored, styled) : anchored ? anchoredRead(content) : newRead(content);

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
export function readPlaced(content: string, anchored: boolean, styled?: Styled): Read {
  const words: string[] = [];
  let rest = content;
  for (let m = lineLead(rest); m !== null; m = lineLead(rest)) {
    words.push(...(m[1] ?? "").split(" · "));
    rest = rest.slice(m[0].length + 1);
  }
  const own = /footer/u.test(words[1] ?? "") ? "footer" : "header";
  const kept = words.filter((w, i) => i < 2 || w.toLowerCase() !== own);
  return readContent(kept.length === 0 ? content : `[${kept.join(" · ")}] ${rest}`, anchored, styled);
}

/** What a line's words get wrong: a sign opened and never closed, a span's look no save sets, or a bare ¶. */
function textSlip(text: ReturnType<typeof parseInline>): Slip | null {
  if (text.unclosed !== null) return unclosedSlip(text.unclosed);
  if (text.badLook !== undefined) return lookSlip(text.badLook);
  if (text.looseLook !== undefined) return looseSlip(text.looseLook);
  return tokensMatchText(text.tokens).includes(PARAGRAPH_BREAK) ? BREAK_SLIP : null;
}
