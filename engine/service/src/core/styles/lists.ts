// A new list, as the Bullets and Numbering buttons make one: a w:num over a definition of the asked kind. A bulleted
// list reuses the all-bullet definition of a list the document shows; a numbered one copies such a numbered definition
// into a new one, because lists over one definition share its counter, so a reused one would number on from the old
// list; one typed in a form of its own copies the list beside it, and one in a list style takes that style's own
// (ops/list-beside.ts). Without one of its kind the document gains Word's plain nine levels, Word's default bullet
// first.
import { levelsOf, type Numbering } from "./numbering.ts";
import type { TypedNumbers } from "./typed-numbers.ts";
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

/**
 * The first definition of the kind among those the document's lists show (`shown`) that is plain enough to share: no
 * level tied to a style.
 */
function ownOf(
  numbering: Numbering,
  shown: ReadonlySet<string>,
  kind: ListKind,
  level: number,
): string | null {
  for (const [id, levels] of numbering.abstracts) {
    if (!shown.has(id) || numbering.links.has(id) || !levels.has(level)) continue;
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
 * The new list of `kind` that a format at `level` makes: ids one above every id the numbering part uses, the same for
 * every new list of a batch, which ops/new-lists.ts then moves apart. `shown`: the definitions the document's lists
 * show (ops/list-beside.ts listsShown); `from`: the definition it takes, when the caller names one (listBeside,
 * styleList).
 */
export function newList(
  numbering: Numbering,
  shown: ReadonlySet<string>,
  kind: ListKind,
  level: number,
  numbers?: TypedNumbers,
  from: string | null = null,
): NewList {
  const numId = highest(numbering.nums.keys()) + 1;
  const own = from ?? ownOf(numbering, shown, kind, level);
  const fresh = String(
    highest([...numbering.abstracts.keys()].map((id) => Number.parseInt(id, 10) || 0)) + 1,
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
