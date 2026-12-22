// A new list, as the Bullets and Numbering buttons make one: a w:num over a definition of the asked kind. A bulleted
// list reuses the all-bullet definition of a list the document shows, where it has all nine levels, else copies it; a
// numbered one copies such a numbered definition in its own form (1. for one typed so, not R1) into a new one,
// because lists over one definition share its counter, so
// a reused one would number on from the old list; one typed in a form of its own copies the list beside it, and one in
// a list style takes that style's own
// (ops/list-beside.ts). Without one of its kind the document gains Word's plain nine levels, Word's default bullet
// first.
import { levelsOf, type LevelDef, type Numbering } from "./numbering.ts";
import type { OutlineLevel, TypedNumbers } from "./typed-numbers.ts";
import type { StyleSheet } from "./styles.ts";

export type ListKind = "bullet" | "number";

/** A new list's definition: a new w:num `numId` over abstract definition `abstract`, which is new unless `reuse`. */
export interface NewList {
  readonly k: "list";
  readonly kind: ListKind;
  readonly numId: number;
  readonly abstract: string;
  /** The document's definition the list reuses as it is ("reuse") or copies the levels of ("copy"); null: Word's. */
  readonly from: { readonly how: "reuse" | "copy"; readonly abstract: string } | null;
  /** A numbered list's level numbered as its first number was typed (typed-numbers.ts). */
  readonly numbers?: { readonly level: number; readonly as: TypedNumbers };
  /** A multi-level list's levels as typed, each its own text and start (typed-numbers.ts outlineLevels). */
  readonly outline?: readonly OutlineLevel[];
}

/** Bullets as Word's default list draws them, by level: Symbol's bullet, a letter o, Wingdings' square. */
const BULLETS = [
  ["", "Symbol"],
  ["o", "Courier New"],
  ["", "Wingdings"],
] as const;
const NUMBERS = ["decimal", "lowerLetter", "lowerRoman"] as const;

/** Word's "1. 1.1. 1.1.1." list's indents by level, left and hanging, in twentieths of a point. */
const OUTLINE_INDENTS = [
  [360, 360],
  [792, 432],
  [1224, 504],
  [1728, 648],
  [2232, 792],
  [2736, 936],
  [3240, 1080],
  [3744, 1224],
  [4320, 1440],
] as const;

/**
 * Word's multi-level list's nine levels, decimal, by level, before each takes its typed text (typed-numbers.ts
 * withOutline).
 */
export const outlineDefault = (): string[] =>
  OUTLINE_INDENTS.map(
    ([left, hanging], k) =>
      `<w:lvl w:ilvl="${k}"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%${k + 1}."/>` +
      `<w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${left}" w:hanging="${hanging}"/></w:pPr></w:lvl>`,
  );

/**
 * The first of the document's own multi-level numbered definitions among those its lists show: its second level's
 * number holds the first's (as "%1.%2"). A new multi-level list copies its indents and fonts; null for none.
 */
export function outlineOf(numbering: Numbering, shown: ReadonlySet<string>): string | null {
  for (const [id, levels] of numbering.abstracts) {
    if (!shown.has(id) || numbering.links.has(id)) continue;
    const [one, two] = [levels.get(0), levels.get(1)];
    if (one === undefined || two === undefined || one.fmt === "bullet") continue;
    if (two.text.includes("%1") && two.text.includes("%2")) return id;
  }
  return null;
}

/** The levels Word's lists have, 0 to 8. */
const LEVELS = 9;

/** Word's plain nine levels of a kind, under the w prefix, each one's markup by level. */
export function levelsOfKind(kind: ListKind): string[] {
  return Array.from({ length: LEVELS }, (_, k) => {
    const indent = (hanging: number): string =>
      `<w:pPr><w:ind w:left="${720 * (k + 1)}" w:hanging="${hanging}"/></w:pPr>`;
    if (kind === "bullet") {
      const [char, font] = BULLETS[k % 3] ?? BULLETS[0];
      return (
        `<w:lvl w:ilvl="${k}"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="${char}"/>` +
        `<w:lvlJc w:val="left"/>${indent(360)}<w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:hint="default"/></w:rPr></w:lvl>`
      );
    }
    const fmt = NUMBERS[k % 3] ?? "decimal";
    const roman = fmt === "lowerRoman";
    return (
      `<w:lvl w:ilvl="${k}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="%${k + 1}."/>` +
      `<w:lvlJc w:val="${roman ? "right" : "left"}"/>${indent(roman ? 180 : 360)}</w:lvl>`
    );
  });
}

const highest = (ids: Iterable<number>): number => Math.max(0, ...ids);

/** Whether a definition has each of the levels Word's lists have. */
function everyLevel(numbering: Numbering, abstract: string): boolean {
  const levels = numbering.abstracts.get(abstract);
  for (let k = 0; k < LEVELS; k++) if (levels?.has(k) !== true) return false;
  return true;
}

/** The level a list numbers at: its override's, else its definition's; undefined when it has no such level. */
function levelAt(
  numbering: Numbering,
  sheet: StyleSheet,
  numId: number,
  ilvl: number,
): LevelDef | undefined {
  const num = numbering.nums.get(numId);
  return (
    num?.overrides.get(ilvl)?.level ??
    (num === undefined
      ? undefined
      : numbering.abstracts.get(levelsOf(numbering, sheet, num.abstract))?.get(ilvl))
  );
}

/** The kind a list shows at a level: bullet when its level is one, else number; null when it has no such level. */
export function kindAt(
  numbering: Numbering,
  sheet: StyleSheet,
  numId: number,
  ilvl: number,
): ListKind | null {
  const def = levelAt(numbering, sheet, numId, ilvl);
  if (def === undefined) return null;
  return def.fmt === "bullet" ? "bullet" : "number";
}

/** The form a level numbers in: its format and its text with "%" for its own number, "decimal %." for "%1.". */
const formOf = (d: LevelDef | undefined, ilvl: number): string | null =>
  d === undefined ? null : `${d.fmt} ${d.text.replaceAll(`%${ilvl + 1}`, "%")}`;

/** The form a list shows at a level (formOf); null when it has no such level. */
export const formAt = (
  numbering: Numbering,
  sheet: StyleSheet,
  numId: number,
  ilvl: number,
): string | null => formOf(levelAt(numbering, sheet, numId, ilvl), ilvl);

/** Word's own list styles, List Bullet and List Number 2: one is a list's look, however its count runs on. */
const LIST_STYLE = /^list /iu;

/** An item its paragraph style alone numbers: the style's name, and whether it numbers in the new list's form. */
export interface StyledItem {
  readonly style: string;
  readonly same: boolean;
}

/**
 * The styles that number the clauses of a text and are no look of a new list, from each line of a story with words, an
 * item its style alone numbers or null: those that number in another form than the new list's, as "Clause 1:", or whose
 * count runs on across other lines, as a contract's does.
 */
export function clauseStyles(lines: Iterable<StyledItem | null>): ReadonlySet<string> {
  const [seen, clauses] = [new Set<string>(), new Set<string>()];
  let last: string | null = null;
  for (const item of lines) {
    const style = item === null || LIST_STYLE.test(item.style) ? null : item.style;
    if (style !== null && (item?.same === false || (style !== last && seen.has(style)))) clauses.add(style);
    if (style !== null) seen.add(style);
    last = style;
  }
  return clauses;
}

/** The form a new numbered list's level takes: the typed number's, else 1.'s, as Word's Numbering button gives it. */
export const numberedForm = (typed?: TypedNumbers): string =>
  typed === undefined ? "decimal %." : `${typed.fmt} ${typed.text}`;

/**
 * The first definition of the kind among `ids` that is plain enough to share: no level tied to a style. A numbered one
 * is in the new list's form (numberedForm): at its first level for a list typed
 * 1., so that one never takes an R1 or a 1) list's numbers; at `level` for one typed in a form of its own (`numbers`),
 * which where none is takes the first from a decimal first level, as the copy's level is then numbered as typed.
 */
export function ownOf(
  numbering: Numbering,
  ids: readonly string[],
  kind: ListKind,
  level: number,
  numbers?: TypedNumbers,
): string | null {
  const only = (defs: readonly LevelDef[], bullet: boolean): boolean =>
    defs.every((d) => (d.fmt === "bullet") === bullet);
  const levelsIn = (id: string) => numbering.abstracts.get(id) ?? new Map<number, LevelDef>();
  const plain = ids.map((id) => [id, levelsIn(id)] as const).filter(
    ([id, levels]) =>
      !numbering.links.has(id) &&
      levels.has(level) &&
      [...levels.values()].every((d) => d.pStyle === null),
  );
  if (kind === "bullet") return plain.find(([, l]) => only([...l.values()], true))?.[0] ?? null;
  const numbered = plain.filter(([, l]) => only([...l.values()], false));
  const [form, at] = [numberedForm(numbers), numbers === undefined ? 0 : level];
  const own = numbered.find(([, l]) => formOf(l.get(at), at) === form);
  if (own !== undefined || numbers === undefined) return own?.[0] ?? null;
  return numbered.find(([, l]) => l.get(0)?.fmt === "decimal")?.[0] ?? null;
}

/**
 * The new list of `kind` that a format at `level` makes: ids one above every id the numbering part uses, the same for
 * every new list of a batch, which ops/new-lists.ts then moves apart. `shown`: the definitions the document's lists
 * show (ops/list-beside.ts listsShown); `from`: the definition it takes, when the caller names one (listBeside,
 * likeList, styleList).
 */
export function newList(
  numbering: Numbering,
  shown: ReadonlySet<string>,
  kind: ListKind,
  level: number,
  numbers?: TypedNumbers,
  from: string | null = null,
  outline?: readonly OutlineLevel[],
): NewList {
  const numId = highest(numbering.nums.keys()) + 1;
  const ids = [...numbering.abstracts.keys()];
  // A multi-level list copies the one the caller names, else the document's own multi-level list, else takes Word's.
  const own =
    outline === undefined
      ? (from ??
        ownOf(
          numbering,
          ids.filter((id) => shown.has(id)),
          kind,
          level,
          numbers,
        ))
      : (from ?? outlineOf(numbering, shown));
  const fresh = String(
    highest(ids.map((id) => Number.parseInt(id, 10) || 0)) + 1,
  );
  // A bulleted list shares a definition of all of Word's levels; one of fewer, as a List Bullet's of one, is copied
  // with Word's levels below it, so an item typed one level in has a level to join.
  if (own !== null && kind === "bullet" && everyLevel(numbering, own))
    return { k: "list", kind, numId, abstract: own, from: { how: "reuse", abstract: own } };
  return {
    k: "list",
    kind,
    numId,
    abstract: fresh,
    from: own === null ? null : { how: "copy", abstract: own },
    ...(numbers === undefined || kind !== "number" ? {} : { numbers: { level, as: numbers } }),
    ...(outline === undefined || kind !== "number" ? {} : { outline }),
  };
}
