// One cell of a row line read into its paragraphs, each with its {anchor}, the words of its [ ], its marker and ⟨label⟩.
import type { InlineToken } from "@agentic-office/contracts";
import type { CellForm } from "@agentic-office/contracts/folder";
import {
  atomEnd,
  bracketEnd,
  ESCAPABLE,
  heightOf,
  isFaceWord,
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
import { cellLead, leadWords } from "./lead.ts";
import type { Marker } from "./line.ts";
import {
  faceSaid,
  inLook,
  isMarkWord,
  NO_LOOK,
  overWords,
  wordLook,
  type Styled,
  type WordLook,
} from "./word-look.ts";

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

/** A place that the merge of the cell before it covers. */
export const MERGED = "⟨merged⟩";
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
  /** The face, the marks and the language its words give the cell's words after them. */
  readonly given: WordLook;
  /** Look words of a body line's that a cell's paragraph takes none of, as "keep with next" or "top rule 1 pt". */
  readonly left: readonly string[];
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

/** A paragraph's word that starts as an indent, tab stops, a height or a language does, in no form it takes. */
export const unread = (w: string): boolean =>
  unreadParaWord(w) || unreadHeightWord(w) || heightOf(w, "rows") !== null || unreadLangWord(w);

const CELL_LIKE = /^like \{([0-9a-z]{6})\}$/u;
const isLookWord = (w: string): boolean =>
  isParaLookWord(w) || isAlignWord(w) || isSpaceWord(w) || FILL_WORD.test(w);
/** A look word of a body line's that no cell's paragraph takes. */
const isLeftWord = (w: string): boolean => !isLookWord(w) && spacingWord(w, {});
const isGivenWord = (w: string, styled: Styled): boolean =>
  !isLookWord(w) && !isLeftWord(w) && (isFaceWord(w) || (isMarkWord(w) && !styled.has(w)));
/** A word that is none of a look reads as the paragraph's style, but one of a look in no form a save reads or a fact. */
const isTagWord = (w: string): boolean =>
  w !== "" && !unread(w) && w !== "all hidden" && w !== "other formatting";

/**
 * Leading [look words] of `h.rest` read onto `h`, one [ ] after another: each word an indent, tab, alignment or space
 * word, a cell's fill, a look of its words, a [like {anchor}], or in the first [ ] at most one style tag. A [ ] that
 * holds any other word starts the cell's text.
 */
function lookHead(h: Head, styled: Styled, first = true): Head {
  const lead = cellLead(h.rest);
  const words = lead === null ? [] : leadWords(lead[1] ?? "");
  const tags = words.filter(
    (w) => !isLookWord(w) && !CELL_LIKE.test(w) && !isLeftWord(w) && !isGivenWord(w, styled),
  );
  if (lead === null || tags.length > (first ? 1 : 0) || !tags.every(isTagWord)) return h;
  const fill = words.flatMap((w) => FILL_WORD.exec(w)?.[1] ?? []).at(-1) ?? h.fill;
  const like = words.flatMap((w) => CELL_LIKE.exec(w)?.[1] ?? []).at(-1) ?? null;
  const next: Head = {
    ...h,
    look: [...h.look, ...words.filter((w) => isLookWord(w) && !FILL_WORD.test(w))],
    fill: fill === null || fill === "none" ? fill : fill.toUpperCase(),
    tag: tags[0] ?? h.tag,
    like: like === null || !isAnchor(like) ? h.like : like,
    given: overWords(h.given, wordLook(words.filter((w) => isGivenWord(w, styled)))),
    left: [...h.left, ...words.filter(isLeftWord)],
    rest: h.rest.slice(lead[0].length),
  };
  return lookHead(next, styled, false);
}

const headless = (part: string): Head =>
  anchorHead({
    id: null,
    look: [],
    fill: null,
    tag: null,
    like: null,
    given: NO_LOOK,
    left: [],
    rest: part,
  });

/** A cell paragraph's leading {anchor} and [look words], in either order, and the text after them. */
const partHead = (part: string, styled: Styled): Head =>
  anchorHead(lookHead(headless(part), styled));

/** A cell paragraph's marker: as a block line's, but always before words, so a lone "-" or "#" stays words. */
const CELL_HEADING = /^(#{1,9}) (?= *\S)/u;
const CELL_ITEM = /^((?: {2})*)- (?= *\S)/u;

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

/** The words of a cell's part after its {anchor}, its [ ]s, its marker and its ⟨label⟩, as they stand at its end. */
export const partWords = (part: string): string => partForm(partHead(part, new Set())).rest;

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

export interface Cell {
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
  /** What its paragraphs' [ ] ask for that the save leaves out, each as the receipt says it. */
  readonly left: readonly string[];
  /** A word of a cell paragraph's leading [ ] that names an indent, tab stops or a language in no form a save reads. */
  readonly unread: string | null;
  /** A fill where a cell takes none: on a paragraph after its cell's first, or on ⟨merged above⟩. */
  readonly strayFill: boolean;
}

/** What a cell's [ ] asks for that is left out while the rest of its line is written. */
function leftSaid(left: readonly string[], faces: readonly string[]): string[] {
  const words = [...new Set(left)];
  const every = words.map((w) => `cells ${w}`).join(" · ");
  return [
    ...(words.length === 0
      ? []
      : [
          `a table's cell takes no [${words.join(" · ")}], so the line was written without it: for every cell of the table, write [${every}] on its ⟦table⟧ line.`,
        ]),
    ...(faces.length === 0
      ? []
      : [`a cell with no words shows no [${faces.join(" · ")}], so the line was written without it.`]),
  ];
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
  left: [],
  unread: null,
  strayFill: false,
};

/** One cell's text: its paragraphs, each bare ¶ with a space on either side a break, or none under a merge. */
export function cellOf(text: string, styled: Styled): Cell {
  if (text === MERGED) return EMPTY;
  const merged = partHead(text, styled);
  if (merged.id === null && merged.rest === MERGED_ABOVE)
    return { ...EMPTY, above: true, strayFill: merged.fill !== null };
  const parts = splitOutside(text, "¶");
  const read = parts.map((p, i) => {
    const from = i > 0 && p.startsWith(" ") ? 1 : 0;
    const to = i < parts.length - 1 && p.endsWith(" ") ? p.length - 1 : p.length;
    const part = p.slice(from, Math.max(from, to));
    const span = cutSpan(part, parts.slice(i + 1));
    const before = span ?? partHead(part, styled);
    const { form, rest } = span === null ? partForm(before) : formIn(span);
    // A look typed after the marker, as "- [bold] words", is the paragraph's too.
    const late = span === null && form?.marker !== undefined;
    const head = late ? lookHead({ ...before, rest }, styled, false) : { ...before, rest };
    const lead = span === null ? leadWords(cellLead(head.rest)?.[1] ?? "") : [];
    return { head, form, odd: lead.find(unread) };
  });
  const heads = read.map((r) => r.head);
  // Read as one text, so a span or a mark opened in one paragraph and closed in a later one is on each between them.
  const { tokens, unclosed, badLook = null, looseLook = null } = parseInline(
    heads.map((h) => h.rest).join(PARAGRAPH_BREAK),
    true,
  );
  // The look the cell's first [ ] gives its words is that of each of its paragraphs, but where one says its own.
  const given = heads[0]?.given ?? NO_LOOK;
  const paras = paragraphsOf(tokens).map((p, i) =>
    inLook(p, i === 0 ? given : overWords(given, heads[i]?.given ?? NO_LOOK)),
  );
  const empty = tokens.every((t) => t.t === "text" && t.text.trim() === "");
  return {
    paras,
    ids: heads.map((h) => h.id),
    looks: heads.map((h) => h.look),
    forms: read.map((r) => r.form),
    fill: heads[0]?.fill ?? null,
    above: false,
    unclosed,
    badLook,
    looseLook,
    left: leftSaid(heads.flatMap((h) => h.left), empty ? heads.flatMap((h) => faceSaid(h.given)) : []),
    unread: read.find((r) => r.odd !== undefined)?.odd ?? null,
    strayFill: heads.slice(1).some((h) => h.fill !== null),
  };
}
