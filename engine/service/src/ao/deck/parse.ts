// A slide file read back into its tree: the forms render.ts writes, and the forms the guide gives for new pieces and
// new slides. Two spaces are one depth; a piece's children are the lines deeper than it, up to the next line at its
// depth or above. An anchor the base knows as a piece starts a piece; any other a paragraph.
import { headRule } from "@agentic-office/contracts/marks";
import { altIn, chartDraft, chartLine, chartOf, chartOwn, ownSet, worded, type ChartDraft } from "./parse-chart.ts";
import {
  lineTail,
  noBoxWhy,
  pieceHeadOf,
  type PieceHead,
  plainOf,
  unescapeCells,
  wordsIn,
} from "./parse-line.ts";
import { marksOnWords } from "./fact-runs.ts";
import { boxLines, draftPara, noteLines, type DraftPara } from "./marks.ts";
import { holderOf, underBlocks, type Line } from "./new-lines.ts";
import { allPieces } from "./tree.ts";
import type {
  CellNode,
  FlagNode,
  HeadNode,
  ItemNode,
  Known,
  PieceNode,
  RowNode,
  SlideDoc,
  Stray,
} from "./tree.ts";

const ANCHORED = /^\{([a-z0-9]+)\}(?: (.*))?$/u;
/** A table row's line: `| words | words |`. */
const ROW = /^\|.*\|$/u;

/** The file's lines with their depth; blank lines dropped. */
function linesOf(text: string): Line[] {
  const out: Line[] = [];
  text.split("\n").forEach((raw, i) => {
    const t = raw.replace(/\r$/u, "");
    // A tab in the indent is one depth; a tab in the words is the words' own.
    const indent = /^[ \t]*/u.exec(t)?.[0] ?? "";
    const s = t.slice(indent.length);
    if (s.trim() === "") return;
    const typed = Math.floor(indent.replace(/\t/gu, "  ").length / 2);
    if (typed > 0 || !s.startsWith("⚑")) out.push({ n: i + 1, depth: typed, s });
    // A ⚑ line at the left edge is of the line above it, and one above every line is of none.
    else if (out.length > 0) out.push({ n: i + 1, depth: (out.at(-1)?.depth ?? 0) + 1, s });
  });
  return out;
}

/** The head line's parts: anchor, number, layout, section, hidden, and the rest as written. */
export function headOf(s: string): HeadNode {
  const parts = s.replace(/^#\s*/u, "").split(" · ");
  const first = (parts[0] ?? "").replace(/^\{[a-z0-9]+\}\s*/u, "");
  const number = /^slide (\d+)\s*$/u.exec(first)?.[1];
  const anchor = /^\{([a-z0-9]+)\}/u.exec(parts[0] ?? "")?.[1] ?? null;
  const quoted = (key: string): string | null => {
    const part = parts.find((x) => x.startsWith(`${key} `));
    if (part === undefined) return null;
    const v = part.slice(key.length + 1).trim();
    return /^".*"$/u.test(v) ? v.slice(1, -1) : v;
  };
  const section = quoted("section");
  return {
    anchor,
    number: number === undefined ? null : Number(number),
    layout: quoted("layout"),
    section: section === null ? null : plainOf(lineTail(section)),
    hidden: parts.some((x) => x.trim() === "hidden"),
    background: quoted("background"),
    others: parts
      .slice(1)
      .map((x) => x.trim())
      .filter((x) => x !== "" && x !== "hidden" && !/^(?:layout|section|background) /u.test(x)),
  };
}

interface Draft {
  paras: DraftPara[];
  rows: RowNode[];
  chart: ChartDraft | null;
  alt: PieceNode["alt"];
  altTitle: PieceNode["altTitle"];
  flags: FlagNode[];
  members: PieceNode[];
  items: { fields: { key: string; value: string; line: number }[]; line: number }[];
  /** A pieces block, whose children are its items. */
  readonly pieces: boolean;
  /** Whether the piece holds no words, so that a line that sets something of it does so at any depth under it. */
  readonly wordless: boolean;
  /** A new drawing's lines of SVG, which its children are; null for any other piece. */
  readonly drawn: { text: string; line: number }[] | null;
}

const isChart = (label: string): boolean => /^chart\b|· chart\b|^\S+ · chart/u.test(label);

/** A ⚑ line, under the paragraph above it when it sits deeper than that paragraph. */
function flag(draft: Draft, l: Line, d: number): void {
  const prev = draft.paras.at(-1);
  const under = prev !== undefined && l.depth > d + prev.level ? prev.anchor : null;
  draft.flags.push({ text: l.s, line: l.n, paragraph: under });
}

/** Whether a line under the first row of a table typed new is the rule Markdown has there, `| --- | :-: |`, and no row. */
const isHeadRule = (rows: readonly RowNode[], cells: readonly CellNode[]): boolean =>
  rows.length === 1 &&
  (rows[0]?.cells ?? []).every((c) => c.anchor === null) &&
  headRule(cells.map((c) => c.text)) !== null;

/** One child line of a piece at depth d; returns how many lines it took (a member takes its own children). */
function child(draft: Draft, lines: readonly Line[], k: number, d: number, known: Known): number {
  const l = lines[k];
  if (l === undefined) return 1;
  if (l.s.startsWith("⚑")) {
    flag(draft, l, d);
    return 1;
  }
  const own = l.depth === d + 1 || draft.wordless;
  if (own && l.s.startsWith("alt title:")) {
    draft.altTitle = worded(draft.altTitle, { text: lineTail(l.s.slice(10).trimStart()), line: l.n });
    return 1;
  }
  if (own && l.s.startsWith("alt:")) {
    draft.alt = worded(draft.alt, { text: lineTail(l.s.slice(4).trimStart()), line: l.n });
    return 1;
  }
  const alt = draft.chart === null ? null : altIn(l.s);
  if (alt !== null) {
    draft.alt = worded(draft.alt, { text: alt, line: l.n });
    return 1;
  }
  if (draft.drawn !== null) {
    draft.drawn.push({ text: l.s, line: l.n });
    return 1;
  }
  if (l.s.startsWith("|")) {
    const cells = unescapeCells(l.s);
    if (!isHeadRule(draft.rows, cells)) draft.rows.push({ cells, line: l.n });
    return 1;
  }
  if (draft.chart !== null && chartLine(draft.chart, l)) return 1;
  if (draft.pieces) return item(draft, l);
  const m = ANCHORED.exec(l.s);
  if (m !== null && known.pieces.has(m[1] ?? "")) {
    const end = blockEnd(lines, k);
    draft.members.push(pieceOf(lines.slice(k, end), known));
    return end - k;
  }
  const anchor = m === null ? null : (m[1] ?? null);
  const words = m === null ? l.s : (m[2] ?? "");
  draft.paras.push(draftPara(words, { anchor, level: Math.max(1, l.depth - d), line: l.n }, known));
  return 1;
}

/** The keys of a composed piece's lines. */
export const ITEM_KEYS = ["label", "stat", "heading", "text", "icon", "number", "badge", "chip", "tone", "bar"] as const;
/** Words typed for a key that a piece names otherwise. */
export const MEANT_KEYS: Readonly<Record<string, string>> = {
  when: "label",
  date: "label",
  title: "heading",
  value: "stat",
  figure: "stat",
  body: "text",
  description: "text",
};
/** Where one line gives a piece its next key, as in `stat: 47 / text: leaks / icon: droplets`. */
const NEXT_KEY = new RegExp(` +[/·|] +(?=(?:${[...ITEM_KEYS, ...Object.keys(MEANT_KEYS)].join("|")}): )`, "u");

/** A line of a composed piece, one key or several. */
function item(draft: Draft, l: Line): number {
  for (const s of l.s.split(NEXT_KEY)) field(draft, { ...l, s });
  return 1;
}

/** One key of a piece with its value, which starts a piece after `- `; words with no key are the piece's text. */
function field(draft: Draft, l: Line): void {
  // A dash alone starts a piece, whose words are the lines under it.
  if (/^-\s*$/u.test(l.s)) {
    draft.items.push({ fields: [], line: l.n });
    return;
  }
  const m = /^(- )?([a-z]+): ?(.*)$/u.exec(l.s);
  if (m === null) {
    draft.items
      .at(-1)
      ?.fields.push({ key: "text", value: wordsIn(l.s.replace(/^- /u, "")), line: l.n });
    return;
  }
  const own = { key: m[2] ?? "", value: wordsIn(m[3] ?? ""), line: l.n };
  if (m[1] !== undefined || draft.items.length === 0) draft.items.push({ fields: [own], line: l.n });
  else draft.items.at(-1)?.fields.push(own);
}

/** The index after a block that starts at k: the next line at its depth or above. */
function blockEnd(lines: readonly Line[], k: number): number {
  const d = lines[k]?.depth ?? 0;
  let end = k + 1;
  while (end < lines.length && (lines[end]?.depth ?? 0) > d) end++;
  return end;
}

/** Whether a line starts a new piece of a kind, on its own or in the placeholder it names. */
const isA = (head: PieceHead, kind: "pieces" | "drawing"): boolean =>
  head.kind === kind || (head.kind === "placeholder" && new RegExp(`^${kind}\\b`, "u").test(head.text ?? ""));

/** A piece's words and facts, the bold and italic on its line the marks of its words. */
function wordsOf(head: PieceHead, draft: Draft): Pick<PieceNode, "facts" | "text" | "paras"> {
  const own = { facts: head.facts, text: head.text, paras: boxLines(draft.paras) };
  const words = head.kind === null || head.kind === "text box" || head.kind === "placeholder";
  return words && draft.chart === null && draft.rows.length === 0 && !draft.pieces ? marksOnWords(own) : own;
}

/** A piece and its children, from its block's lines. */
function pieceOf(block: readonly Line[], known: Known): PieceNode {
  const [first, ...rest] = block;
  if (first === undefined) throw new Error("an empty block");
  const typed = pieceHeadOf(first.s, known.size);
  const charted = isChart(typed.label) || typed.kind === "chart" || (typed.kind === "placeholder" && /^chart\b/u.test(typed.text ?? ""));
  const chart = charted ? chartDraft() : null;
  const own = chart === null ? null : chartOwn(typed);
  const head = own?.head ?? typed;
  const draft: Draft = {
    paras: [],
    rows: [],
    chart,
    alt: null,
    altTitle: null,
    flags: [],
    members: [],
    items: [],
    pieces: isA(head, "pieces"),
    wordless: ["table", "chart", "picture", "drawing"].includes(holderOf(first.s) ?? ""),
    drawn: isA(head, "drawing") ? [] : null,
  };
  for (let k = 0; k < rest.length;) k += child(draft, rest, k, first.depth, known);
  if (chart !== null && own !== null) ownSet(chart, own, first.n);
  const alt = own?.parts.map(altIn).findLast((x) => x !== null) ?? null;
  const items: ItemNode[] = draft.items;
  return {
    ...head,
    line: first.n,
    last: block.at(-1)?.n ?? first.n,
    depth: first.depth,
    ...wordsOf(head, draft),
    rows: draft.rows,
    chart: chart === null ? null : chartOf(chart, known, head.anchor),
    alt: alt === null ? draft.alt : { text: alt, line: first.n },
    altTitle: draft.altTitle,
    flags: draft.flags,
    members: draft.members,
    items,
    drawn: draft.drawn ?? [],
  };
}

function notesOf(block: readonly Line[], known: Known): Notes {
  const [first, ...rest] = block;
  const anchor = /^notes \{([a-z0-9]+)\}/u.exec(first?.s ?? "")?.[1] ?? null;
  const draft: Draft = {
    paras: [],
    rows: [],
    chart: null,
    alt: null,
    altTitle: null,
    flags: [],
    members: [],
    items: [],
    pieces: false,
    wordless: false,
    drawn: null,
  };
  for (let k = 0; k < rest.length;) k += child(draft, rest, k, 0, known);
  const inline = /^notes(?: \{[a-z0-9]+\})?: ?(.+)$/u.exec(first?.s ?? "")?.[1];
  const paras =
    inline === undefined || inline === "none"
      ? noteLines(draft.paras)
      : [
          { anchor: null, level: 1, text: wordsIn(inline), line: first?.n ?? 0, unbulleted: false, number: null },
          ...noteLines(draft.paras),
        ];
  return { anchor, paras };
}

type Notes = NonNullable<SlideDoc["notes"]>;
const joinedNotes = (first: Notes | null, second: Notes): Notes =>
  first === null ? second : { anchor: first.anchor ?? second.anchor, paras: [...first.paras, ...second.paras] };

/**
 * The lines of a piece and its members whose box is none: a new piece's whole, which then is not read as one; a line of
 * the deck's own alone, whose piece stays where it is.
 */
const badBoxes = (piece: PieceNode, isNew: boolean): Stray[] =>
  allPieces([piece]).flatMap((p) =>
    p.badBox === null
      ? []
      : [{ line: p.line, why: noBoxWhy(p.badBox), ...(isNew && p === piece ? { piece } : {}) }],
  );

/** A slide's number, date and footer are its own, whatever anchor heads the line. */
const FOOT = /^(?:slide number|date|footer)\b/u;

/**
 * The new piece a line on a slide that stands is, where an anchor no line of the folder has heads it as the lines beside
 * it have theirs: read without that anchor, which is its name. Null for a line that starts no piece: words alone.
 */
function madeUp(block: readonly Line[], rest: string, name: string, known: Known): PieceNode | null {
  const [first, ...under] = block;
  if (first === undefined || known.anchors?.has(name) !== false || FOOT.test(rest)) return null;
  const piece = pieceOf([{ ...first, s: rest }, ...under], known);
  return piece.kind === "placeholder" && piece.box === null && piece.badBox === null ? null : { ...piece, called: name };
}

/** The lines of a new slide's file that start a block as it is read, by number: its places, its pieces and its notes. */
export function blockHeads(text: string, layouts: Readonly<Record<string, readonly string[]>>): ReadonlySet<number> {
  const [head, ...rest] = linesOf(text);
  if (head === undefined) return new Set();
  const { lines } = underBlocks(rest, headOf(head.s).layout ?? "", layouts);
  const under = new Set(lines.filter((l) => l.depth > 0).map((l) => l.n));
  return new Set(lines.filter((l) => l.depth === 0 && !under.has(l.n)).map((l) => l.n));
}

/** The layouts whose lines are counted, by the names ao's own starter gives them. */
const COUNTED = /^(?:agenda|closing)$/iu;

type Layouts = Readonly<Record<string, readonly string[]>>;
const NO_LAYOUTS: Layouts = {};
/** The texts parsed last with a deck's names: a save's steps each read every slide, most of which nobody edited. */
/** `layouts`: null for a slide that stands, whose lines name no place of its layout. */
const PARSED = new WeakMap<Known, Map<string, { readonly layouts: Layouts | null; readonly doc: SlideDoc }>>();
const TEXTS = 2000;

export function parseSlide(text: string, base: Known, layouts: Layouts = NO_LAYOUTS): SlideDoc {
  let texts = PARSED.get(base);
  if (texts === undefined || texts.size > TEXTS) PARSED.set(base, (texts = new Map()));
  const had = texts.get(text);
  if (had !== undefined && (had.layouts === null || had.layouts === layouts)) return had.doc;
  const doc = parsedAnew(text, base, layouts);
  texts.set(text, { layouts: doc.head?.anchor == null ? layouts : null, doc });
  return doc;
}

function parsedAnew(text: string, base: Known, layouts: Layouts): SlideDoc {
  const lines = linesOf(text);
  const head = lines[0]?.s.startsWith("#") === true ? headOf(lines[0].s) : null;
  const known: Known = COUNTED.test(head?.layout ?? "") ? { ...base, counted: true } : base;
  const rest = head === null ? lines : lines.slice(1);
  const isNew = head?.anchor == null;
  const { lines: body, readAs } = isNew ? underBlocks(rest, head?.layout ?? "", layouts) : { lines: rest, readAs: [] };
  const pieces: PieceNode[] = [];
  const strays: Stray[] = [];
  const flags: FlagNode[] = [];
  const foreign: string[] = [];
  let notes: SlideDoc["notes"] = null;
  // The block just read when it is a piece's, which a table row written at the left edge under its rows joins.
  let last: readonly Line[] | null = null;
  for (let k = 0; k < body.length;) {
    const end = blockEnd(body, k);
    const block = body.slice(k, end);
    const l = body[k];
    k = end;
    if (l === undefined) continue;
    // A table's row or a drawing's element at the left edge under its block is a line of it.
    const row =
      l.depth === 0 &&
      ((ROW.test(l.s) && (pieces.at(-1)?.rows.length ?? 0) > 0) || (l.s.startsWith("<") && pieces.at(-1)?.kind === "drawing"));
    if (row && last !== null) {
      last = [...last, { ...l, depth: 1 }, ...block.slice(1)];
      pieces[pieces.length - 1] = pieceOf(last, known);
      continue;
    }
    last = null;
    // A second notes line, typed under notes that stand, adds its lines to theirs.
    if (/^notes(?: \{[a-z0-9]+\})?:/u.test(l.s)) {
      notes = joinedNotes(notes, notesOf(block, known));
      flags.push(...block.filter((x) => x.s.startsWith("⚑")).map((x) => ({ text: x.s, line: x.n, paragraph: null })));
    }
    // The slide's own ⚑ lines under its head say what a viewer sees.
    else if (l.depth > 0 && l.s.startsWith("⚑") && pieces.length === 0 && notes === null)
      flags.push({ text: l.s, line: l.n, paragraph: null });
    else if (l.depth > 0)
      strays.push({ line: l.n, why: "it is indented with no line above it to belong to" });
    else {
      const m = ANCHORED.exec(l.s);
      const mine = m === null || known.pieces.has(m[1] ?? "");
      const made = mine || head?.anchor == null ? null : madeUp(block, m[2] ?? "", m[1] ?? "", known);
      if (made !== null) {
        strays.push(...badBoxes(made, true));
        if (made.badBox === null) pieces.push(made);
        last = made.badBox === null ? block : null;
        continue;
      }
      // A new slide's line with an anchor the deck lacks is read as a new piece (ao's new-slide.ts).
      if (!mine && head?.anchor != null)
        strays.push({
          line: l.n,
          why: `{${m?.[1] ?? ""}} is not a piece of this deck`,
          piece: pieceOf(block, known),
        });
      else {
        const piece = pieceOf(block, known);
        const added = m === null || isNew;
        strays.push(...badBoxes(piece, added));
        if (added && piece.badBox !== null) continue;
        if (!mine) foreign.push(m?.[1] ?? "");
        pieces.push(piece);
        last = block;
      }
    }
  }
  return { head, pieces, notes, flags, strays, foreign, readAs };
}
