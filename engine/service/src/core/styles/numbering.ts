// List labels (ECMA-376 17.9): abstract definitions, numbering instances with their overrides, definitions that take
// their levels from a numbering style, and the counters a reader's numbering runs in document order. formats.ts
// computes each number format a public source defines; any other gives null, which the projection prints as "label not
// computed".
import { attr, child, children, intAttr, wVal, type Named } from "../wml/names.ts";
import { formatNumber } from "./formats.ts";
import { readParaProps, type ParaProps } from "./para.ts";
import { readRunProps, type RunProps } from "./props.ts";
import type { StyleSheet } from "./styles.ts";

export interface LevelDef {
  readonly start: number;
  readonly fmt: string;
  readonly text: string;
  readonly pStyle: string | null;
  readonly legal: boolean;
  /** w:lvlRestart: the 1-based level whose use restarts this one, 0 for never; null restarts after any higher level. */
  readonly restart: number | null;
  /** The level's own w:ind, which its items take where they set none. */
  readonly indent: Pick<ParaProps, "left" | "first">;
  /** The level's numbers have a size of its own, whatever their paragraphs' marks state. */
  readonly sized: boolean;
  /** Its own run properties, and the token of its w:lvl. */
  readonly run: RunProps;
  readonly at: number;
}
interface NumDef {
  readonly abstract: string;
  /** By level: a start override, a replacement level, or both. */
  readonly overrides: ReadonlyMap<
    number,
    { readonly start: number | null; readonly level: LevelDef | null }
  >;
}
export interface Numbering {
  readonly nums: ReadonlyMap<number, NumDef>;
  readonly abstracts: ReadonlyMap<string, ReadonlyMap<number, LevelDef>>;
  /** By abstract definition: the numbering style its w:numStyleLink names. */
  readonly links: ReadonlyMap<string, string>;
}

export const NO_NUMBERING: Numbering = { nums: new Map(), abstracts: new Map(), links: new Map() };

function readLevel(n: Named, lvl: number): LevelDef {
  const v = (name: string): string | undefined => {
    const c = child(n, lvl, name);
    return c < 0 ? undefined : wVal(n, c);
  };
  const legal = child(n, lvl, "w:isLgl");
  const restart = child(n, lvl, "w:lvlRestart");
  const { left, first } = readParaProps(n, child(n, lvl, "w:pPr"));
  return {
    indent: { ...(left === undefined ? {} : { left }), ...(first === undefined ? {} : { first }) },
    // 17.9.25: "If this element is omitted, the starting value shall be zero (0)."
    start: Number.parseInt(v("w:start") ?? "0", 10) || 0,
    restart: restart < 0 ? null : intAttr(n, restart, "w", "val"),
    fmt: v("w:numFmt") ?? "decimal",
    text: v("w:lvlText") ?? "",
    pStyle: v("w:pStyle") ?? null,
    legal: legal >= 0 && (wVal(n, legal) ?? "1") !== "0",
    sized: child(n, child(n, lvl, "w:rPr"), "w:sz") >= 0,
    run: readRunProps(n, child(n, lvl, "w:rPr")).props,
    at: lvl,
  };
}

function readLevels(n: Named, owner: number): Map<number, LevelDef> {
  const levels = new Map<number, LevelDef>();
  for (const c of children(n, owner)) {
    if (n.name[c] !== "w:lvl") continue;
    const ilvl = intAttr(n, c, "w", "ilvl");
    if (ilvl !== null && !levels.has(ilvl)) levels.set(ilvl, readLevel(n, c));
  }
  return levels;
}

function readNum(n: Named, num: number): NumDef | null {
  const abs = child(n, num, "w:abstractNumId");
  const abstract = abs < 0 ? undefined : wVal(n, abs);
  if (abstract === undefined) return null;
  const overrides = new Map<number, { start: number | null; level: LevelDef | null }>();
  for (const c of children(n, num)) {
    if (n.name[c] !== "w:lvlOverride") continue;
    const ilvl = intAttr(n, c, "w", "ilvl");
    if (ilvl === null) continue;
    const so = child(n, c, "w:startOverride");
    const lvl = child(n, c, "w:lvl");
    overrides.set(ilvl, {
      start: so < 0 ? null : intAttr(n, so, "w", "val"),
      level: lvl < 0 ? null : readLevel(n, lvl),
    });
  }
  return { abstract, overrides };
}

export function readNumbering(n: Named | null): Numbering {
  if (n === null || n.name[n.t.root] !== "w:numbering") return NO_NUMBERING;
  const abstracts = new Map<string, ReadonlyMap<number, LevelDef>>();
  const nums = new Map<number, NumDef>();
  const links = new Map<string, string>();
  for (const c of children(n, n.t.root)) {
    if (n.name[c] === "w:abstractNum") {
      const id = attr(n, c, "w", "abstractNumId");
      if (id === undefined || abstracts.has(id)) continue;
      abstracts.set(id, readLevels(n, c));
      const link = child(n, c, "w:numStyleLink");
      const style = link < 0 ? undefined : wVal(n, link);
      if (style !== undefined) links.set(id, style);
    } else if (n.name[c] === "w:num") {
      const id = intAttr(n, c, "w", "numId");
      const def = readNum(n, c);
      if (id !== null && def !== null && !nums.has(id)) nums.set(id, def);
    }
  }
  return { nums, abstracts, links };
}

/**
 * The abstract definition whose levels a list uses: its own, or, when it names a numbering style with
 * w:numStyleLink, the definition of that style's w:numPr (the one whose w:styleLink names the style). A broken link
 * or a loop gives the definition itself.
 */
export function levelsOf(numbering: Numbering, sheet: StyleSheet, abstract: string): string {
  let at = abstract;
  for (let hops = 0; hops < 4; hops++) {
    const style = numbering.links.get(at);
    const numId = style === undefined ? null : (sheet.byId.get(style)?.numPr?.numId ?? null);
    const next = numId === null ? undefined : numbering.nums.get(numId)?.abstract;
    if (next === undefined || next === at || !numbering.abstracts.has(next)) return at;
    at = next;
  }
  return at;
}

/** Level `ilvl` of list `numId`: its level override's, else its definition's. */
export function listLevel(
  numbering: Numbering,
  sheet: StyleSheet,
  numId: number,
  ilvl: number,
): LevelDef | undefined {
  const num = numbering.nums.get(numId);
  if (num === undefined) return undefined;
  const levels = numbering.abstracts.get(levelsOf(numbering, sheet, num.abstract));
  return num.overrides.get(ilvl)?.level ?? levels?.get(ilvl);
}

/** True when list `numId` has level `ilvl`: in its definition, or in a level override of the list. */
export function hasLevel(
  numbering: Numbering,
  sheet: StyleSheet,
  numId: number,
  ilvl: number,
): boolean {
  const num = numbering.nums.get(numId);
  if (num === undefined) return false;
  if ((num.overrides.get(ilvl)?.level ?? null) !== null) return true;
  return numbering.abstracts.get(levelsOf(numbering, sheet, num.abstract))?.has(ilvl) === true;
}

/** The level a paragraph numbered through its style takes: the one linked to that style, else 0. */
export function styleLevel(
  numbering: Numbering,
  sheet: StyleSheet,
  numId: number,
  pStyle: string | null,
): number {
  const num = numbering.nums.get(numId);
  const levels =
    num === undefined
      ? undefined
      : numbering.abstracts.get(levelsOf(numbering, sheet, num.abstract));
  if (levels === undefined || pStyle === null) return 0;
  for (const [ilvl, def] of levels) if (def.pStyle === pStyle) return ilvl;
  return 0;
}

const BULLETS: Readonly<Record<string, string>> = {
  "": "•",
  "": "▪",
  "": "➢",
  "": "✓",
  "": "❖",
  "": "□",
};

/** Counts list items in reading order. One per story: a story's numbering never continues another's. */
export class ListCounter {
  private readonly numbering: Numbering;
  private readonly sheet: StyleSheet;
  private readonly counters = new Map<string, (number | null)[]>();
  private readonly started = new Set<number>();

  constructor(numbering: Numbering, sheet: StyleSheet) {
    this.numbering = numbering;
    this.sheet = sheet;
  }

  /** Whether it counts on from here as `was` does. */
  isAt({ counters, started }: ListCounter): boolean {
    return (
      this.counters.size === counters.size &&
      this.started.size === started.size &&
      [...started].every((id) => this.started.has(id)) &&
      [...counters].every(([k, c]) => this.counters.get(k)?.every((x, i) => x === c[i]) === true)
    );
  }

  private abstractOf(num: NumDef): string {
    return levelsOf(this.numbering, this.sheet, num.abstract);
  }

  private levelDef(num: NumDef, ilvl: number): LevelDef | undefined {
    return (
      num.overrides.get(ilvl)?.level ??
      this.numbering.abstracts.get(this.abstractOf(num))?.get(ilvl)
    );
  }

  /**
   * The counters of the list's definition, which every instance of it shares. An instance's first item at a level it
   * overrides starts that level again. The levels above it count on, as a clause's (a) that starts again leaves the
   * clauses their numbers; one with no number yet shows the override's, so a list that opens at level 3 of overrides
   * 24, 4, 1 reads 24.4.1.
   */
  private countersOf(num: NumDef, numId: number, at: number): (number | null)[] {
    const key = this.abstractOf(num);
    let c = this.counters.get(key);
    if (c === undefined) {
      c = Array.from({ length: 9 }, () => null);
      this.counters.set(key, c);
    }
    if (this.started.has(numId)) return c;
    const startAt = (ilvl: number): number | null => num.overrides.get(ilvl)?.start ?? null;
    for (let k = 0; k < at; k++) c[k] ??= startAt(k);
    const start = startAt(at);
    if (start !== null) {
      this.started.add(numId);
      c.fill(null, at);
      c[at] = start - 1;
    }
    return c;
  }

  /** Restarts the levels below ilvl that its use restarts (every one). */
  private restartBelow(num: NumDef, c: (number | null)[], ilvl: number): void {
    for (let d = ilvl + 1; d < 9; d++) {
      const restart = this.levelDef(num, d)?.restart ?? null;
      if (restart === null || (restart !== 0 && ilvl < restart)) c[d] = null;
    }
  }

  /** A counter that stands where this one does, and goes on by itself, by other definitions where they are given. */
  copy(numbering: Numbering = this.numbering): ListCounter {
    const c = new ListCounter(numbering, this.sheet);
    for (const [key, counts] of this.counters) c.counters.set(key, [...counts]);
    for (const numId of this.started) c.started.add(numId);
    return c;
  }

  /**
   * Advances the list and returns the item's label, and the counts of its level and those above it as a reader has them;
   * null when the list or a format is not computed. `lang`: the language of the paragraph's mark, for the formats whose
   * label is words.
   */
  next(numId: number, ilvl: number, lang: string | null): { readonly label: string | null; readonly counts: readonly number[] } | null {
    const num = this.numbering.nums.get(numId);
    if (num === undefined || ilvl < 0 || ilvl > 8) return null;
    const lvl = this.levelDef(num, ilvl);
    if (lvl === undefined) return null;
    const c = this.countersOf(num, numId, ilvl);
    // A level that no item has used yet shows its first number in this one's label, and counts on from there.
    for (let k = 0; k < ilvl; k++) c[k] ??= this.levelDef(num, k)?.start ?? null;
    c[ilvl] = (c[ilvl] ?? lvl.start - 1) + 1;
    this.restartBelow(num, c, ilvl);
    const counts = c.slice(0, ilvl + 1).map((value, at) => value ?? this.levelDef(num, at)?.start ?? 1);
    if (lvl.fmt === "bullet") return { label: BULLETS[lvl.text] ?? lvl.text, counts };
    let ok = true;
    const label = lvl.text.replace(/%([1-9])/g, (_, k: string) => {
      const at = Number(k) - 1;
      const def = at === ilvl ? lvl : this.levelDef(num, at);
      const value = c[at] ?? def?.start ?? 1;
      const fmt = lvl.legal && at !== ilvl ? "decimal" : (def?.fmt ?? "decimal");
      const shown = formatNumber(fmt, value, lang);
      if (shown === null) ok = false;
      return shown ?? "";
    });
    return { label: ok ? label : null, counts };
  }
}
