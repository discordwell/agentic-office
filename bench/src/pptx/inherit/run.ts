// A run's effective look: face, size, bold, italic, caps and colour, each from the first place in its body's chain
// that states it. Free text takes p:style's a:fontRef for face and colour after its own list style; a table cell takes
// its table style's band text style. A table style missing from ppt/tableStyles.xml leaves the face, bold, italic and
// colour it would set not computed, measured with what the chain gives below it.
import type { FontRef } from "@agentic-office/contracts";
import type { DeckRead, RunProps, SlideRead, TableStyleRead } from "../reader/index.ts";
import { chainOf, layoutOf, type Chain, type LookSource, type TextAt } from "./chain.ts";
import { colorMap, resolveColor, type EffectiveColor } from "./color.ts";
import { bandParts } from "./table-bands.ts";

export type RunFact = "face" | "size" | "color" | "bold";
export interface EffectiveRun {
  /** The typeface drawn, after a theme reference resolves through the master's theme. */
  readonly face: string;
  /** The face as written: a theme font or a name. */
  readonly fontRef: FontRef;
  readonly sizePt: number;
  readonly bold: boolean;
  readonly italic: boolean;
  readonly caps: "none" | "small" | "all";
  readonly color: EffectiveColor;
  readonly from: Readonly<Record<RunFact, LookSource>>;
  readonly notComputed: readonly ("face" | "bold" | "italic" | "color")[];
}

/** The application's defaults, partly inferred: 18 pt, +mn-lt, not bold or italic, tx1. */
const APPLICATION: RunProps = {
  latin: "+mn-lt",
  size: 1800,
  bold: false,
  italic: false,
  caps: "none",
  color: { kind: "scheme", slot: "tx1", mods: [] },
};

interface Candidate {
  readonly source: LookSource;
  readonly props: RunProps;
  /** A table style the part does not hold: what it would set is not computed. */
  readonly missing?: boolean;
}

const THEME_FONT = /^\+(mj|mn)-(lt|ea|cs)$/;

export function fontRefOf(face: string): FontRef {
  const m = THEME_FONT.exec(face);
  if (m === null) return { name: face };
  return { theme: m[1] === "mj" ? "major" : "minor", script: (m[2] ?? "lt") as "lt" | "ea" | "cs" };
}

export function faceOf(ref: FontRef, chain: Chain): string {
  if ("name" in ref) return ref.name;
  const scheme = ref.theme === "major" ? chain.theme?.fonts.major : chain.theme?.fonts.minor;
  return scheme?.[ref.script === "lt" ? "latin" : ref.script] ?? "";
}

function tableStep(deck: DeckRead, chain: Chain, at: TextAt): Candidate | null {
  if (!("piece" in at) || at.cell === undefined || chain.piece.table === null) return null;
  const id = chain.piece.table.style;
  if (id === null) return null;
  const style: TableStyleRead | undefined = deck.tableStyles.get(id);
  if (style === undefined) return { source: "table_style", props: {}, missing: true };
  const look: Record<string, unknown> = {};
  for (const part of bandParts(chain.piece.table, at.cell[0], at.cell[1])) {
    const p = style.parts.get(part);
    if (p === undefined) continue;
    if (p.bold !== undefined) look["bold"] = p.bold;
    if (p.italic !== undefined) look["italic"] = p.italic;
    if (p.color !== undefined) look["color"] = p.color;
    if (p.font !== undefined)
      look["latin"] =
        "name" in p.font ? p.font.name : `+${p.font.theme === "major" ? "mj" : "mn"}-lt`;
  }
  return { source: "table_style", props: look };
}

function shapeStyleStep(chain: Chain): Candidate | null {
  const ref = chain.piece.style?.fontRef;
  if (chain.kind !== "free" || ref === null || ref === undefined) return null;
  const latin = ref.idx === "major" ? "+mj-lt" : ref.idx === "minor" ? "+mn-lt" : undefined;
  return {
    source: "shape_style",
    props: {
      ...(latin === undefined ? {} : { latin }),
      ...(ref.color === null ? {} : { color: ref.color }),
    },
  };
}

function candidates(
  deck: DeckRead,
  chain: Chain,
  at: TextAt,
  level: number,
  own: RunProps | undefined,
  declared: boolean,
): Candidate[] {
  const out: Candidate[] = own === undefined || declared ? [] : [{ source: "run", props: own }];
  for (const step of chain.steps) {
    if (declared && step.source === "shape") continue;
    if (step.source === "presentation") {
      const extra = shapeStyleStep(chain) ?? tableStep(deck, chain, at);
      if (extra !== null) out.push(extra);
    }
    const def = step.props(level)?.defRun;
    if (def !== undefined) out.push({ source: step.source, props: def });
  }
  out.push({ source: "application", props: APPLICATION });
  return out;
}

type Key = "latin" | "size" | "bold" | "italic" | "caps" | "color";
const stated = (props: RunProps, key: Key): boolean =>
  props[key] !== undefined && !(key === "latin" && props.latin === "");

interface Picked<V> {
  readonly value: V;
  readonly source: LookSource;
  /** A missing table style came before the answer. */
  readonly unknown: boolean;
}

function pick<K extends Key>(list: readonly Candidate[], key: K): Picked<NonNullable<RunProps[K]>> {
  let unknown = false;
  for (const c of list) {
    if (c.missing === true) unknown = true;
    if (stated(c.props, key))
      return { value: c.props[key] as NonNullable<RunProps[K]>, source: c.source, unknown };
  }
  return { value: APPLICATION[key] as NonNullable<RunProps[K]>, source: "application", unknown };
}

function resolve(
  deck: DeckRead,
  slide: SlideRead,
  chain: Chain,
  list: readonly Candidate[],
): EffectiveRun {
  const face = pick(list, "latin");
  const size = pick(list, "size");
  const bold = pick(list, "bold");
  const italic = pick(list, "italic");
  const color = pick(list, "color");
  const map =
    chain.kind === "notes"
      ? colorMap([deck.notesMaster?.clrMap])
      : colorMap([slide.clrMapOvr, layoutOf(deck, slide)?.clrMapOvr, chain.master?.clrMap]);
  const ref = fontRefOf(face.value);
  const picked = { face, bold, italic, color };
  return {
    face: faceOf(ref, chain),
    fontRef: ref,
    sizePt: size.value / 100,
    bold: bold.value,
    italic: italic.value,
    caps: pick(list, "caps").value,
    color: resolveColor(color.value, map, chain.theme),
    from: { face: face.source, size: size.source, color: color.source, bold: bold.source },
    notComputed: (["face", "bold", "italic", "color"] as const).filter((k) => picked[k].unknown),
  };
}

/** A run's look; `run` -1 is the paragraph's end mark (a:endParaRPr). Null when `at` names no text body. */
export function effectiveRun(
  deck: DeckRead,
  slide: SlideRead,
  at: TextAt,
  paragraph: number,
  run: number,
): EffectiveRun | null {
  const chain = chainOf(deck, slide, at);
  const p = chain?.body.paragraphs[paragraph];
  if (chain === null || p === undefined) return null;
  const r = run < 0 ? undefined : p.runs[run];
  const own =
    run < 0 ? (p.end ?? undefined) : r === undefined || r.kind === "math" ? undefined : r.props;
  return resolve(deck, slide, chain, candidates(deck, chain, at, p.level, own, false));
}

/** The look the chain declares past the run and the shape: the run with its slide and shape overrides removed. */
export function declaredRun(
  deck: DeckRead,
  slide: SlideRead,
  at: TextAt,
  paragraph: number,
): EffectiveRun | null {
  const chain = chainOf(deck, slide, at);
  const p = chain?.body.paragraphs[paragraph];
  if (chain === null || p === undefined) return null;
  return resolve(deck, slide, chain, candidates(deck, chain, at, p.level, undefined, true));
}
