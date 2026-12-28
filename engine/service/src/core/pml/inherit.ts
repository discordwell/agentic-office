// The inheritance resolver: a property the slide does not state comes from the first level of inherit-chain.ts that
// does. Each answer is kept with its slide (by-slide.ts), so nothing in the view or the writer walks the chain again. A theme
// font resolves through the slide's master's theme; a colour keeps its reference as written and is drawn through the
// slide's colour map.
import type { ColorRef, ColorValue, FontRef } from "@agentic-office/contracts";
import type { Box, Emu } from "@agentic-office/types";
import { NO_FONT_LANG, resolveThemeFont } from "../styles/theme.ts";
import { onceForSlide } from "./by-slide.ts";
import { drawColor } from "./color.ts";
import {
  APPLICATION,
  bodyLevels,
  headOf,
  pieceAt,
  tailOf,
  type Chain,
  type Level,
  type LookSource,
  type TextAt,
} from "./inherit-chain.ts";
import { layoutOf, masterOf, matchPlaceholder } from "./match.ts";
import type {
  BodyProps,
  DeckModel,
  ParaProps,
  PieceModel,
  RunProps,
  SlideModel,
  Spacing,
  ThemeModel,
} from "./model.ts";

export type { LookSource, TextAt };
export { pieceAt };

export interface EffectiveRun {
  readonly face: string;
  readonly fontRef: FontRef;
  readonly sizePt: number;
  readonly bold: boolean;
  readonly italic: boolean;
  readonly caps: "none" | "small" | "all";
  /** ref as written, before the colour map; null for a hex or system colour. */
  readonly color: { readonly ref: ColorRef | null; readonly rgb: string };
  readonly from: Readonly<Record<"face" | "size" | "color" | "bold", LookSource>>;
  /** Set by a table style missing from the part; such values vote in no class. */
  readonly notComputed: readonly ("face" | "bold" | "italic" | "color")[];
  /** The missing table style's id: why notComputed is not empty. */
  readonly missingStyle: string | null;
}

export interface EffectivePara {
  readonly align: "l" | "ctr" | "r" | "just" | "dist";
  readonly rtl: boolean;
  readonly marL: Emu;
  readonly indent: Emu;
  readonly lineSpacing: Spacing;
  readonly before: Spacing;
  readonly after: Spacing;
  readonly bullet: NonNullable<ParaProps["bullet"]>;
  /** The colour its bullet or number has of its own; absent where it is its words'. */
  readonly markColor?: ColorValue;
  readonly from: Readonly<Record<"align" | "marL" | "bullet", LookSource>>;
}

type Found<T> = { readonly value: T; readonly source: LookSource };

function firstRun<K extends keyof RunProps>(
  levels: readonly Level[],
  key: K,
): Found<NonNullable<RunProps[K]>> {
  for (const l of [...levels, APPLICATION]) {
    const v = (l.run ?? l.para?.defRun)?.[key];
    if (v !== undefined) return { value: v, source: l.source };
  }
  throw new Error(`the application level has no ${key}`);
}

function firstPara<K extends keyof ParaProps>(
  levels: readonly Level[],
  key: K,
): Found<NonNullable<ParaProps[K]>> {
  for (const l of [...levels, APPLICATION]) {
    const v = l.para?.[key];
    if (v !== undefined) return { value: v, source: l.source };
  }
  throw new Error(`the application level has no ${key}`);
}

const THEME_NAMES: Readonly<Record<"lt" | "ea" | "cs", string>> = {
  lt: "HAnsi",
  ea: "EastAsia",
  cs: "Bidi",
};

/** +mj-lt to majorHAnsi and its kin before resolveThemeFont, which takes only Word's ST_Theme names. */
export function faceOf(ref: FontRef, theme: ThemeModel): string {
  if ("name" in ref) return ref.name;
  const name = `${ref.theme}${THEME_NAMES[ref.script]}`;
  return (
    resolveThemeFont(theme.fonts, NO_FONT_LANG, name) ??
    `+${ref.theme === "major" ? "mj" : "mn"}-${ref.script}`
  );
}

function runFrom(levels: readonly Level[], chain: Omit<Chain, "levels">): EffectiveRun {
  const font = firstRun(levels, "font");
  const size = firstRun(levels, "size");
  const bold = firstRun(levels, "bold");
  const italic = firstRun(levels, "italic");
  const color = firstRun(levels, "color");
  const late = (f: Found<unknown>): boolean => f.source !== "run" && f.source !== "shape";
  const notComputed =
    chain.missingStyle === null
      ? []
      : (
          [
            ["face", font],
            ["bold", bold],
            ["italic", italic],
            ["color", color],
          ] as const
        )
          .filter(([, f]) => late(f))
          .map(([k]) => k);
  return {
    face: faceOf(font.value, chain.theme),
    fontRef: font.value,
    sizePt: size.value / 100,
    bold: bold.value,
    italic: italic.value,
    caps: firstRun(levels, "caps").value,
    color: drawColor(color.value, { theme: chain.theme.colors, map: chain.map }),
    from: { face: font.source, size: size.source, color: color.source, bold: bold.source },
    notComputed,
    missingStyle: chain.missingStyle,
  };
}

const keyOf = (at: TextAt, ...rest: readonly (string | number)[]): string => JSON.stringify([at, ...rest]);

function chainOf(deck: DeckModel, slide: SlideModel, at: TextAt, paragraph: number) {
  const level = paragraphOf(deck, slide, at, paragraph)?.level ?? 1;
  const tail = tailOf(deck, slide, at, level);
  const p = tail?.body.paragraphs[paragraph];
  return tail === null || p === undefined ? null : { tail, p };
}

function paragraphOf(deck: DeckModel, slide: SlideModel, at: TextAt, paragraph: number) {
  if ("notes" in at) return slide.notes?.body?.paragraphs[paragraph] ?? null;
  const piece = pieceAt(slide.pieces, at.piece);
  const body =
    at.cell === undefined ? piece?.text : piece?.table?.rows[at.cell[0]]?.cells[at.cell[1]]?.text;
  return body?.paragraphs[paragraph] ?? null;
}

/** The levels run `run` of the paragraph takes its look from; a run index past the last names its end mark. */
function runLevels(deck: DeckModel, slide: SlideModel, at: TextAt, paragraph: number, run: number) {
  const c = chainOf(deck, slide, at, paragraph);
  if (c === null) return null;
  const x = c.p.runs[run];
  const own = x === undefined ? c.p.end : x.kind === "math" ? c.p.props.defRun : x.props;
  const props: RunProps = own ?? {};
  return { levels: [...headOf(c.tail.body, c.p, props), ...c.tail.tail], tail: c.tail };
}

/** What run `run` of the paragraph draws of each property that it or a level above it states; null for no paragraph. */
export function drawnRun(
  deck: DeckModel,
  slide: SlideModel,
  at: TextAt,
  paragraph: number,
  run: number,
): { readonly props: RunProps; readonly theme: ThemeModel; readonly map: Chain["map"] } | null {
  return onceForSlide(deck, slide, keyOf(at, "drawn", paragraph, run), () => {
    const l = runLevels(deck, slide, at, paragraph, run);
    if (l === null) return null;
    const stated = [...l.levels, APPLICATION].map((x) => x.run ?? x.para?.defRun ?? {});
    return { props: Object.assign({}, ...stated.reverse()) as RunProps, theme: l.tail.theme, map: l.tail.map };
  });
}

/** The colour run `run` of the paragraph shows, as the file writes it, its modifiers with it; null where there is none. */
export function writtenColor(
  deck: DeckModel,
  slide: SlideModel,
  at: TextAt,
  paragraph: number,
  run: number,
): ColorValue | null {
  const l = runLevels(deck, slide, at, paragraph, run);
  return l === null ? null : firstRun(l.levels, "color").value;
}

/** What run `run` of the paragraph shows; a run index past the last names the paragraph's end mark. */
export function effectiveRun(
  deck: DeckModel,
  slide: SlideModel,
  at: TextAt,
  paragraph: number,
  run: number,
): EffectiveRun {
  const r = onceForSlide(deck, slide, keyOf(at, "run", paragraph, run), () => {
    const l = runLevels(deck, slide, at, paragraph, run);
    return l === null ? null : runFrom(l.levels, l.tail);
  });
  if (r === null) throw new RangeError(`no paragraph ${paragraph} at ${JSON.stringify(at)}`);
  return r;
}

/**
 * Where a declared look starts: the matched layout placeholder, or the master, which is what a layout's own
 * class differs from.
 */
export type DeclaredFrom = "layout" | "master";

const declaredLevels = (tail: readonly Level[], from: DeclaredFrom): readonly Level[] =>
  from === "layout" ? tail : tail.filter((l) => l.source !== "layout");

/** The chain past the run, the paragraph and the body's list style: the look with slide and shape overrides removed. */
export function declaredRun(
  deck: DeckModel,
  slide: SlideModel,
  at: TextAt,
  paragraph: number,
  from: DeclaredFrom = "layout",
): EffectiveRun {
  const r = onceForSlide(deck, slide, keyOf(at, "declared", from, paragraph), () => {
    const c = chainOf(deck, slide, at, paragraph);
    return c === null ? null : runFrom(declaredLevels(c.tail.tail, from), c.tail);
  });
  if (r === null) throw new RangeError(`no paragraph ${paragraph} at ${JSON.stringify(at)}`);
  return r;
}

/** What the body gives the paragraph's runs: its own list style and the chain past it, not the run's or paragraph's. */
export function bodyRun(
  deck: DeckModel,
  slide: SlideModel,
  at: TextAt,
  paragraph: number,
): EffectiveRun {
  const r = onceForSlide(deck, slide, keyOf(at, "body", paragraph), () => {
    const c = chainOf(deck, slide, at, paragraph);
    // headOf's first level is the run and paragraph; the rest is the body's list style.
    const list = c === null ? [] : headOf(c.tail.body, c.p, null).slice(1);
    return c === null ? null : runFrom([...list, ...c.tail.tail], c.tail);
  });
  if (r === null) throw new RangeError(`no paragraph ${paragraph} at ${JSON.stringify(at)}`);
  return r;
}

function paraFrom(levels: readonly Level[]): EffectivePara {
  const align = firstPara(levels, "align");
  const marL = firstPara(levels, "marL");
  const bullet = firstPara(levels, "bullet");
  const mark = levels.find((l) => l.para?.markColor !== undefined)?.para?.markColor;
  return {
    align: align.value,
    rtl: firstPara(levels, "rtl").value,
    marL: marL.value,
    indent: firstPara(levels, "indent").value,
    lineSpacing: firstPara(levels, "lineSpacing").value,
    before: firstPara(levels, "before").value,
    after: firstPara(levels, "after").value,
    bullet: bullet.value,
    ...(mark === undefined || mark === "text" ? {} : { markColor: mark }),
    from: { align: align.source, marL: marL.source, bullet: bullet.source },
  };
}

export function effectivePara(
  deck: DeckModel,
  slide: SlideModel,
  at: TextAt,
  paragraph: number,
): EffectivePara {
  const r = onceForSlide(deck, slide, keyOf(at, "para", paragraph), () => {
    const c = chainOf(deck, slide, at, paragraph);
    return c === null ? null : paraFrom([...headOf(c.tail.body, c.p, null), ...c.tail.tail]);
  });
  if (r === null) throw new RangeError(`no paragraph ${paragraph} at ${JSON.stringify(at)}`);
  return r;
}

/** The paragraph facts a paragraph at `level` of the body at `at` takes when it states none of its own. */
export function levelPara(
  deck: DeckModel,
  slide: SlideModel,
  at: TextAt,
  level: number,
): EffectivePara | null {
  const t = tailOf(deck, slide, at, level);
  return t === null ? null : paraFrom([...bodyLevels(t.body, level), ...t.tail]);
}

/** The size in points of text at `level` of the body at `at` that states none of its own. */
export function levelSize(deck: DeckModel, slide: SlideModel, at: TextAt, level: number): number | null {
  const t = tailOf(deck, slide, at, level);
  return t === null ? null : runFrom([...bodyLevels(t.body, level), ...t.tail], t).sizePt;
}

/** What text at `level` of the body at `at` takes from past the body's own list style, its layout's in a placeholder. */
export function givenRun(deck: DeckModel, slide: SlideModel, at: TextAt, level: number): EffectiveRun | null {
  const t = tailOf(deck, slide, at, level);
  return t === null ? null : runFrom(t.tail, t);
}

/** declaredRun's paragraph facts: alignment, indents, spacing and bullet with slide and shape overrides removed. */
export function declaredPara(
  deck: DeckModel,
  slide: SlideModel,
  at: TextAt,
  paragraph: number,
  from: DeclaredFrom = "layout",
): EffectivePara {
  const r = onceForSlide(deck, slide, keyOf(at, "declared_para", from, paragraph), () => {
    const c = chainOf(deck, slide, at, paragraph);
    return c === null ? null : paraFrom(declaredLevels(c.tail.tail, from));
  });
  if (r === null) throw new RangeError(`no paragraph ${paragraph} at ${JSON.stringify(at)}`);
  return r;
}

/** The piece's box on the slide and where it came from; computed once, when the deck was read. */
export function effectiveBox(
  _deck: DeckModel,
  _slide: SlideModel,
  piece: PieceModel,
): { readonly box: Box; readonly from: "slide" | "layout" | "master" | "none" } {
  return { box: piece.box, from: piece.boxFrom };
}

const INSETS = { l: 91_440, t: 45_720, r: 91_440, b: 45_720 } as const;

/** A piece's a:bodyPr with what it leaves out taken from its layout and master placeholders, then the defaults. */
export function effectiveBody(deck: DeckModel, slide: SlideModel, piece: PieceModel): BodyProps {
  const own = piece.text?.bodyPr ?? null;
  const m =
    piece.placeholder === null
      ? null
      : matchPlaceholder(layoutOf(deck, slide), masterOf(deck, slide), piece.placeholder);
  const chain = [own, m?.layout?.bodyPr ?? null, m?.master?.bodyPr ?? null].filter(
    (b): b is BodyProps => b !== null,
  );
  const pick = <K extends keyof BodyProps>(k: K): BodyProps[K] | null =>
    chain.map((b) => b[k]).find((v) => v !== null) ?? null;
  const warp = pick("warp");
  const inset = (k: keyof typeof INSETS): Emu =>
    (chain.map((b) => b.insets[k]).find((v) => v !== null) ?? INSETS[k]) as Emu;
  return {
    wrap: pick("wrap") ?? "square",
    insets: { l: inset("l"), t: inset("t"), r: inset("r"), b: inset("b") },
    anchor: pick("anchor") ?? "t",
    vert: pick("vert") ?? "horz",
    columns: pick("columns") ?? 1,
    columnGap: pick("columnGap") ?? (0 as Emu),
    autofit: pick("autofit") ?? { kind: "none" },
    // "textNoShape" says outright that a body is no WordArt, whatever its layout has, as each box does that LibreOffice wrote.
    warp: warp === "textNoShape" ? null : warp,
  };
}
