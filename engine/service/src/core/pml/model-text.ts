// The deck model's text and timing: text bodies, paragraphs, runs and the properties each level states, and the
// animation facts the writer keeps true. Properties are the explicit values only, a run's its own and those its
// paragraph's a:pPr states for its text (text.ts); inherit.ts resolves what a piece shows.
import type { ColorValue, FontRef } from "@agentic-office/contracts";
import type { Emu } from "@agentic-office/types";
import type { Span } from "./model.ts";

export interface TextBody {
  readonly bodyPr: BodyProps;
  readonly lstStyle: ListStyle | null;
  readonly paragraphs: readonly ParagraphModel[];
  readonly src: Span;
}

export type Autofit =
  | { readonly kind: "none" }
  | {
      readonly kind: "shrink";
      readonly fontScale: number | null;
      readonly lnSpcReduction: number | null;
    }
  | { readonly kind: "grow" };

export interface BodyProps {
  readonly wrap: "square" | "none" | null;
  /** null: inherited; the defaults are 0.1, 0.05, 0.1 and 0.05 in. */
  readonly insets: {
    readonly l: Emu | null;
    readonly t: Emu | null;
    readonly r: Emu | null;
    readonly b: Emu | null;
  };
  readonly anchor: "t" | "ctr" | "b" | "just" | "dist" | null;
  readonly vert: string | null;
  readonly columns: number | null;
  readonly columnGap: Emu | null;
  /** a:noAutofit, a:normAutofit, a:spAutoFit; null: inherited. fontScale and lnSpcReduction in percent. */
  readonly autofit: Autofit | null;
  /** a:prstTxWarp: WordArt, fit not computed. */
  readonly warp: string | null;
}

export interface ParagraphModel {
  /** 1 to 9: a:pPr lvl plus 1, as a person counts. */
  readonly level: number;
  readonly props: ParaProps;
  readonly runs: readonly RunModel[];
  /** a:endParaRPr, over the paragraph's own a:defRPr as a run's properties are; null where neither stands. */
  readonly end: RunProps | null;
  readonly src: Span;
}

export type RunModel =
  | { readonly kind: "text"; readonly text: string; readonly props: RunProps; readonly src: Span }
  /** a:br, printed ↵. */
  | { readonly kind: "break"; readonly props: RunProps; readonly src: Span }
  /** slidenum, datetime: an atom. */
  | {
      readonly kind: "field";
      readonly type: string;
      readonly text: string;
      readonly props: RunProps;
      readonly src: Span;
    }
  /** An equation, printed ⟦math⟧, read only. */
  | { readonly kind: "math"; readonly src: Span };

export interface RunProps {
  readonly font?: FontRef;
  readonly ea?: FontRef;
  readonly cs?: FontRef;
  /** Hundredths of a point. */
  readonly size?: number;
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: string;
  readonly strike?: string;
  readonly caps?: "none" | "small" | "all";
  readonly color?: ColorValue;
  readonly spacing?: number;
  readonly baseline?: number;
  readonly link?: { readonly rel: string | null; readonly action: string | null };
}

export type Spacing = { readonly pct: number } | { readonly pts: number };

export type Bullet =
  | { readonly kind: "none" }
  | { readonly kind: "char"; readonly char: string; readonly font: FontRef | null }
  | { readonly kind: "auto"; readonly scheme: string; readonly start: number }
  | { readonly kind: "picture" };

export interface ParaProps {
  readonly align?: "l" | "ctr" | "r" | "just" | "dist";
  /** It runs from right to left; its algn still names an edge of the box as it is drawn. */
  readonly rtl?: boolean;
  readonly marL?: Emu;
  readonly indent?: Emu;
  readonly lineSpacing?: Spacing;
  readonly before?: Spacing;
  readonly after?: Spacing;
  readonly bullet?: Bullet;
  /** The colour of its bullet or number where that has its own; "text": its words'. */
  readonly markColor?: ColorValue | "text";
  /** a:defRPr inside a level, or a paragraph's own, which its runs' properties hold already. */
  readonly defRun?: RunProps;
}

/** By level, 1 to 9 (a:lvl1pPr to a:lvl9pPr); a:defPPr is level 0. */
export type ListStyle = ReadonlyMap<number, ParaProps>;

export interface TimingTarget {
  readonly spid: number;
  /** p:txEl/p:pRg st and end, paragraph indexes from 0. */
  readonly paragraphs: readonly [number, number] | null;
}
export interface TimingModel {
  /** Each p:par of the main sequence that holds effects, with the targets its effects name and its trigger shape. */
  readonly effects: readonly {
    readonly node: Span;
    readonly targets: readonly TimingTarget[];
    readonly trigger: number | null;
  }[];
  /** p:video and p:audio nodes, by their p:cMediaNode target. */
  readonly media: readonly { readonly node: Span; readonly spid: number }[];
  /** p:seq whose p:cTn nodeType is interactiveSeq, by the spid its trigger names. */
  readonly interactive: readonly { readonly node: Span; readonly trigger: number }[];
  /** p:bldP and p:bldGraphic; an editor's save drops them. */
  readonly builds: readonly { readonly spid: number; readonly build: string; readonly src: Span }[];
  readonly src: Span;
}
