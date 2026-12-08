// A new list, as the Bullets and Numbering buttons make one: a w:num over a definition of the asked kind. A bulleted
// list reuses the document's own all-bullet definition; a numbered one copies the document's numbered definition
// into a new one, because lists over one definition share its counter, so a reused one would number on from the old
// list. Without one of its kind the document gains Word's plain nine levels.
import { levelsOf, type Numbering } from "./numbering.ts";
import { typedOffset, type TypedNumbers } from "./typed-numbers.ts";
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
}

/** Bullets as Word's default list draws them, by level: Symbol's bullet, a letter o, Wingdings' square. */
const BULLETS = [
  ["", "Symbol"],
  ["o", "Courier New"],
  ["", "Wingdings"],
] as const;
const NUMBERS = ["decimal", "lowerLetter", "lowerRoman"] as const;

/** Word's plain nine levels of a kind, under the w prefix. */
export function defaultLevels(kind: ListKind): string {
  return Array.from({ length: 9 }, (_, k) => {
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
  }).join("");
}

const highest = (ids: Iterable<number>): number => Math.max(0, ...ids);

/** The kind a list shows at a level: bullet when its level is one, else number; null when it has no such level. */
export function kindAt(
  numbering: Numbering,
  sheet: StyleSheet,
  numId: number,
  ilvl: number,
): ListKind | null {
  const num = numbering.nums.get(numId);
  const def =
    num?.overrides.get(ilvl)?.level ??
    (num === undefined
      ? undefined
      : numbering.abstracts.get(levelsOf(numbering, sheet, num.abstract))?.get(ilvl));
  if (def === undefined) return null;
  return def.fmt === "bullet" ? "bullet" : "number";
}

/** The document's first definition of the kind that is plain enough to share: no level tied to a style. */
function ownOf(numbering: Numbering, kind: ListKind, level: number): string | null {
  for (const [id, levels] of numbering.abstracts) {
    if (numbering.links.has(id) || !levels.has(level)) continue;
    const defs = [...levels.values()];
    if (defs.some((d) => d.pStyle !== null)) continue;
    const fits =
      kind === "bullet"
        ? defs.every((d) => d.fmt === "bullet")
        : levels.get(0)?.fmt === "decimal" && defs.every((d) => d.fmt !== "bullet");
    if (fits) return id;
  }
  return null;
}

/**
 * The new list of `kind` that a format at `level` makes: ids above every id the numbering part uses, the same for
 * every format of the kind, and of the typed numbers, in one batch, so the paragraphs of one call make one list.
 */
export function newList(
  numbering: Numbering,
  kind: ListKind,
  level: number,
  numbers?: TypedNumbers,
): NewList {
  const offset =
    kind === "bullet" ? 1 : numbers === undefined ? 2 : typedOffset(numbers);
  const numId = highest(numbering.nums.keys()) + offset;
  const own = ownOf(numbering, kind, level);
  const fresh = String(
    highest([...numbering.abstracts.keys()].map((id) => Number.parseInt(id, 10) || 0)) + offset,
  );
  if (own !== null && kind === "bullet")
    return { k: "list", kind, numId, abstract: own, from: { how: "reuse", abstract: own } };
  return {
    k: "list",
    kind,
    numId,
    abstract: fresh,
    from: own === null ? null : { how: "copy", abstract: own },
    ...(numbers === undefined || kind !== "number" ? {} : { numbers: { level, as: numbers } }),
  };
}
