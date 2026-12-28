// styles.md: the paragraph styles the body's lines, its cells' paragraphs and the headers' and footers' paragraphs
// have, each with its look and count; the style a line with no tag has, per marker; the tables' styles; and every line
// formatted by hand.
import type { Mark, ProjectedBlock, TextBlock } from "@agentic-office/contracts";
import type { LineAt } from "@agentic-office/contracts/folder";
import { faceWords } from "@agentic-office/contracts/marks";
import { plural } from "@agentic-office/contracts/view";
import type { AnchorId } from "@agentic-office/types";
import { keptWith } from "../../../core/kept.ts";
import { enclosed, nestedTables } from "./body.ts";
import { censusOf, type Count } from "./census.ts";
import { factsOf } from "./lines.ts";
import { ALIGNED, borderWords, sizeWords } from "./look-words.ts";
import { propertiesLine, type Properties } from "./properties.ts";
import type { Stretch } from "./stretch.ts";
import type { StyleLook } from "./style-look.ts";

export interface StylesFacts {
  readonly stretches: readonly Stretch[];
  readonly at: ReadonlyMap<AnchorId, LineAt>;
  readonly defaults: ReadonlyMap<string, string>;
  readonly looks: ReadonlyMap<string, StyleLook>;
  /** "ao": a style's colour shows on its line, and the first line names the face words too. */
  readonly voice?: "ao";
  /** Body lines show their hand-set faces, so "other formatting" is only a mark a word lacks. */
  readonly faced?: boolean;
  /** The file's properties, shown on the last line where a save can set them. */
  readonly properties?: Properties;
  /** The styles the file defines that no line uses (unused-styles.ts). */
  readonly unused?: readonly string[];
  /** The look of each paragraph style no line shows (unused-styles.ts). */
  readonly unseen?: ReadonlyMap<string, StyleLook>;
}

/** "Set by hand" names at most this many lines, then how many more. */
export const BY_HAND_LINES = 40;

const WORDS: Readonly<Record<Mark, string>> = {
  b: "bold",
  i: "italic",
  u: "underlined",
  s: "struck through",
  sup: "superscript",
  sub: "subscript",
};
const andList = (words: readonly string[], join: string): string =>
  words.length < 2
    ? (words[0] ?? "")
    : `${words.slice(0, -1).join(", ")} ${join} ${words.at(-1) ?? ""}`;
const pad = (key: string): string => key.padEnd(Math.max(12, key.length + 1));

/**
 * "Georgia 14 bold", or "Latin font Georgia", "East Asian font SimSun" and "14 bold", then "colour 1F3864" and its own language, "lang de-DE", then its spacing as a save reads it back: "6
 * pt before", "line 1.15", "keep with next", and its border and fill: "boxed in 2F5496", "shaded EAF0F9".
 * diff/styles.ts reads every word back.
 */
function lookWords(look: StyleLook | undefined, ink: boolean): string[] {
  if (look === undefined) return [];
  const face = [look.font, sizeWords(look.size), ...look.marks.map((m) => WORDS[m])].filter(
    (w): w is string => w !== null,
  );
  const spacing = [
    !ink || look.color === null ? null : `colour ${look.color}`,
    ...(ink ? (look.langs ?? []).map((tag) => `lang ${tag}`) : []),
    look.before > 0 ? `${sizeWords(look.before) ?? ""} pt before` : null,
    look.after > 0 ? `${sizeWords(look.after) ?? ""} pt after` : null,
    look.line !== null && look.line !== 1 ? `line ${look.line}` : null,
    look.keep ? "keep with next" : null,
    look.lines ? "keep lines together" : null,
    look.pageBreak ? "page break before" : null,
    ALIGNED[look.align] ?? null,
    borderWords(look.border),
    look.fill === "none" ? null : `shaded ${look.fill}`,
  ].filter((w): w is string => w !== null);
  return [...faceWords(look.fonts ?? {}), ...(face.length === 0 ? [] : [face.join(" ")]), ...spacing];
}

function keyName(key: string): string {
  return key === "" ? "no marker" : key;
}

/** Counts of one marker key and one style as one, the first number they show with them. */
const together = (all: readonly Count[]): { readonly n: number; readonly label: string | null } => ({
  n: all.reduce((n, c) => n + c.n, 0),
  label: all.filter((c) => c.label !== null).sort((a, b) => a.labelled - b.labelled)[0]?.label ?? null,
});

/** One row per marker key: its default style, look, the label its lines start with, and how many lines have it. */
function defaultRows(lines: readonly Count[], facts: StylesFacts): string[] {
  const keys = [...new Set(lines.map((c) => c.key))].sort(
    (a, b) => (a === "-" ? 99 : a.length) - (b === "-" ? 99 : b.length),
  );
  return keys.flatMap((key) => {
    const style = facts.defaults.get(key);
    const { n, label } = together(lines.filter((c) => c.key === key && c.style === style));
    if (style === undefined || n === 0) return [];
    const look = lookWords(facts.looks.get(style), facts.voice === "ao");
    const items =
      key === "-"
        ? [label === null ? "list" : `list ⟨${label}⟩`, ...look]
        : [...look, ...(key !== "" && label !== null ? [`numbered ⟨${label}⟩`] : [])];
    return [`${pad(keyName(key))}${[style, ...items, plural(n, "line")].join(" · ")}`];
  });
}

/** `lines`: in the order their first lines stand in. */
function tagRows(lines: readonly Count[], facts: StylesFacts): string[] {
  const tagged = lines.filter((c) => facts.defaults.get(c.key) !== c.style);
  return [...Map.groupBy(tagged, (c) => c.style)].map(([style, own]) => {
    const look = lookWords(facts.looks.get(style), facts.voice === "ao");
    return `${pad(`[${style}]`)}${[...look, plural(together(own).n, "line")].join(" · ")}`;
  });
}

/**
 * The row each paragraph style no line shows would have, by its name, its count aside: a row typed for one is read
 * against it (diff/styles.ts), as against a shown row.
 */
export function unseenRows(facts: StylesFacts): ReadonlyMap<string, string> {
  return new Map(
    [...(facts.unseen ?? [])].map(
      ([style, look]) =>
        [
          style,
          `${pad(`[${style}]`)}${lookWords(look, facts.voice === "ao").join(" · ")}`,
        ] as const,
    ),
  );
}

/** A header's or footer's paragraph: its style is the file's as a body line's is, and a save spaces it so. */
export const inMargin = (b: ProjectedBlock): boolean =>
  b.scope.startsWith("hdr") || b.scope.startsWith("ftr");

/** A row for each style the headers' and footers' paragraphs have that no body line shows, by its tag. */
function marginRows(
  blocks: readonly ProjectedBlock[],
  shown: ReadonlySet<string>,
  facts: StylesFacts,
): string[] {
  const texts = blocks.filter((b): b is TextBlock => "text" in b && inMargin(b));
  const styles = [...new Set(texts.map((b) => b.style))].filter((s) => !shown.has(s));
  return styles.map((style) => {
    const n = texts.filter((b) => b.style === style).length;
    const look = lookWords(facts.looks.get(style), facts.voice === "ao");
    return `${pad(`[${style}]`)}${[...look, plural(n, "line")].join(" · ")}`;
  });
}

const tablesBy = keptWith<readonly string[]>();
/** The tables by style and the borders they draw: a style's name alone read as no borders. */
function tableRows(body: readonly Stretch[]): string[] {
  const looks = body.flatMap((s) =>
    tablesBy(s, [], () =>
      s.blocks.flatMap((b) => {
        const borders = s.tableBorders.get(b.anchor);
        return b.kind !== "table" ? [] : [borders === undefined ? b.style : `${b.style} · ${borders}`];
      }),
    ),
  );
  return [...Map.groupBy(looks, (l) => l)].map(([look, all]) => `${pad("table")}${look} · ${plural(all.length, "table")}`);
}

/** The marks a block's words print beyond its style's, each set of them once, in order; spaces alone print none. */
function handMarks(b: TextBlock, style: readonly Mark[]): Mark[][] {
  const texts = (tokens: TextBlock["inline"]): Extract<TextBlock["inline"][number], { t: "text" }>[] =>
    tokens.flatMap((t) => (t.t === "link" ? texts(t.children) : t.t === "text" ? [t] : []));
  return texts(b.inline)
    .filter((t) => t.text.trim() !== "")
    .map((t) => t.marks.filter((m) => !style.includes(m)))
    .filter((marks) => marks.length > 0);
}

/** What the texts on one line print by hand. */
interface Hand {
  /** The first text on the line. */
  readonly first: TextBlock;
  readonly sets: ReturnType<typeof handMarks>;
  readonly other: boolean;
}
const handsBy = keptWith<readonly Hand[]>();
const NO_MARKS: readonly Mark[] = [];

/** The lines of a stretch with a word formatted beyond its style: a row's texts are on its line. */
function handsIn(s: Stretch, faced: boolean): Hand[] {
  const inRow = enclosed(s.blocks, nestedTables(s.blocks));
  const lines = Map.groupBy(
    s.blocks.filter((b) => "text" in b),
    (b) => inRow.get(b.anchor) ?? b.anchor,
  );
  return [...lines.values()].flatMap((texts): Hand[] => {
    const [first] = texts;
    const marks = (b: TextBlock): readonly Mark[] => s.styleMarks.get(b.anchor) ?? NO_MARKS;
    const sets = texts.flatMap((b) => handMarks(b, marks(b)));
    const other = texts.some((b) => factsOf(b, marks(b), faced).includes("other formatting"));
    return first === undefined || (sets.length === 0 && !other) ? [] : [{ first, sets, other }];
  });
}

/**
 * What a line's words print by hand: "line 4 has bold words; Normal is not bold". It quotes none of them: the body's
 * line shows them in their marks, and a name taken out there would still be found here until the save.
 */
function handLine({ first, sets, other }: Hand, { file, line }: LineAt): string {
  const where = file === "body.md" ? `line ${line}` : `${file} line ${line}`;
  if (sets.length === 0) return `${where} has other formatting`;
  const marks = [...new Set(sets.flat())].map((m) => WORDS[m]);
  const kinds = new Set(sets.map((s) => andList(s.map((m) => WORDS[m]), "and")));
  const said = [...kinds].map((k) => `${k} words`).join(", ");
  return `${where} has ${said}; ${first.style} is not ${andList(marks, "or")}${other ? "; it has other formatting" : ""}`;
}

/** Each body line with a word formatted beyond its style, in order. */
function byHand(body: readonly Stretch[], facts: StylesFacts): string | null {
  const faced = facts.faced === true;
  const hands = body.flatMap((s) => handsBy(s, [faced], () => handsIn(s, faced)));
  if (hands.length === 0) return null;
  const lines = hands.slice(0, BY_HAND_LINES).flatMap((h) => {
    const at = facts.at.get(h.first.anchor);
    return at === undefined ? [] : [handLine(h, at)];
  });
  const more = hands.length - BY_HAND_LINES;
  const tail = more > 0 ? ` · and ${plural(more, "more line")}` : "";
  return `Set by hand: ${lines.join(" · ")}${tail}`;
}

const LOOK_LINE =
  "To space or mark a style's paragraphs, edit its line: N pt before · N pt after · line 1.15 · keep with next · centered, right-aligned or justified · boxed, top rule, bottom rule or left bar, as top rule in 2F5496 · shaded EAF0F9";
/**
 * ao's: the face and colour words too, which diff/styles.ts reads. Its forms hold no font, size or colour of their own:
 * a model takes an example's values as a design.
 */
const LOOK_LINE_AO =
  "To change a style's look, edit its line: its font, size, bold and italic, as <font> N bold · colour RRGGBB · lang xx-XX · N pt before · N pt after · line N · keep with next · keep lines together · page break before · centered, right-aligned or justified · boxed, top rule, bottom rule or left bar, as top rule in RRGGBB · shaded RRGGBB";

/** The start of the file's first line. */
export const HEADING = "Styles in use";
const UNUSED = "Defined, on no line yet:";

/** The start of the ao help line `l` is, which each layout writes anew from the file; null for any other line. */
export const helpLead = (l: string): string | null =>
  [LOOK_LINE, LOOK_LINE_AO, UNUSED]
    .map((h) => h.slice(0, h.indexOf(":") + 1))
    .find((h) => l.startsWith(h)) ?? null;

/** Said on the first line when the last one is the properties': a reader of style rows takes that line for a fact. */
const PROPERTIES_HINT =
  " · the last line is the file's properties: change the words in its quotes, or empty them";

export function renderStyles(facts: StylesFacts): string {
  const body = facts.stretches.filter((s) => s.scope === "body");
  // A cell's paragraphs count with the body's lines where they show their own style (stretch.ts ownCell).
  const lines = censusOf(body.map((s) => s.blocks)).counts.filter((c) => facts.faced === true || !c.inCell).sort((a, b) => a.first - b.first);
  const hand = byHand(body, facts);
  const props = facts.properties === undefined ? null : propertiesLine(facts.properties);
  return [
    `${HEADING} · a line with no [tag] has the style its marker gives${props === null ? "" : PROPERTIES_HINT}`,
    facts.voice === "ao" ? LOOK_LINE_AO : LOOK_LINE,
    ...defaultRows(lines, facts),
    ...tagRows(lines, facts),
    ...marginRows(facts.stretches.filter((s) => s.scope !== "body").flatMap((s) => s.blocks), new Set(lines.map((c) => c.style)), facts),
    ...tableRows(body),
    ...((facts.unused ?? []).length === 0
      ? []
      : [`${UNUSED} ${(facts.unused ?? []).join(" · ")}`]),
    ...(hand === null ? [] : [hand]),
    ...(props === null ? [] : [props]),
  ]
    .map((l) => `${l}\n`)
    .join("");
}
