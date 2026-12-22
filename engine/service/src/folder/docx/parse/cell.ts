// One cell of a row line read into its paragraphs, each with its {anchor}, the words of its [ ], its marker and ⟨label⟩.
import type { InlineToken } from "@agentic-office/contracts";
import type { CellForm } from "@agentic-office/contracts/folder";
import {
  atomEnd,
  bracketEnd,
  ESCAPABLE,
  isFaceWord,
  isLangWord,
  isParaLookWord,
  PARAGRAPH_BREAK,
  paragraphsOf,
  parseInline,
  unreadHeightWord,
  unreadLangWord,
  unreadParaWord,
} from "@agentic-office/contracts/marks";
import { ANCHOR_ALPHABET, type AnchorId } from "@agentic-office/types";
import { isSpaceWord } from "../diff/own-look.ts";
import { ALIGNS, spacingWord } from "../diff/styles.ts";
import { inLanguage } from "./language.ts";
import { cellLead, leadWords } from "./lead.ts";
import type { Marker } from "./line.ts";

export const isAnchor = (s: string): s is AnchorId =>
  s.split("").every((c) => ANCHOR_ALPHABET.includes(c));
export const LABEL: RegExp = /^⟨([^⟩]*)⟩ ?/u;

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
export const isAlignWord = (w: string): boolean => Object.hasOwn(ALIGNS, w);

/** A word that starts as an indent, tab stops, a height or a language does, in no form a save reads. */
export const unread = (w: string): boolean =>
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
export function cellOf(text: string): Cell {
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
