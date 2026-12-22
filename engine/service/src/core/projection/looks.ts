// A run's own face as the folder shows it: its font, size, colour and highlight where they differ from what its
// styles give, so a line can show and take a hand-set look. Colour 000000 reads as auto, which draws black.
// Its language too, where its styles give another: the one of the w:lang slot its text's script is checked by. Its font
// is the typeface its letters are drawn in, one for each script they are written in where those differ.
import type { RunLook } from "@agentic-office/contracts";
import { facesNamed, LANGUAGE_TAG, sameFace, type Script } from "@agentic-office/contracts/marks";
import {
  drawnIn,
  effectiveProps,
  langOf,
  statesFont,
  type LanguageSlot,
  type RunProps,
  type StyleSheet,
} from "../styles/index.ts";

/** What a run's face is compared with: its paragraph's style, with the run's character style. */
export interface LookBase {
  readonly sheet: StyleSheet;
  readonly pStyle: string | null;
  /** The scripts whose typefaces every text shows, whatever its letters; else those its letters are written in. */
  readonly scripts?: readonly Script[];
}
const LATIN: readonly Script[] = ["latin"];

const colorOf = (c: string | undefined): string | undefined => {
  const v = c?.toUpperCase();
  return v === undefined || v === "AUTO" || v === "000000" ? undefined : v;
};
const highlightOf = (h: string | undefined): string | undefined => (h === "none" ? undefined : h);
const sizeOf = (sz: string | undefined): number | undefined => {
  const n = sz === undefined ? NaN : Number(sz) / 2;
  return Number.isFinite(n) ? n : undefined;
};

/** The typefaces `props` give letters of `scripts`: one for all where it is, else those of `own` alone. */
function fontsOf(props: RunProps, scripts: readonly Script[], own: readonly Script[]): RunLook {
  if (own.length === 0) return {};
  const all = facesNamed(scripts, (s) => drawnIn(props, s));
  return all.font === undefined
    ? Object.fromEntries(own.map((s) => [s, drawnIn(props, s)]).filter(([, f]) => f !== undefined))
    : all;
}

/**
 * The face `props` gives that `styled` does not, or null when they show alike. `scripts`: those the run's letters are
 * written in; `slot`: the w:lang slot whose language checks the run's text (styles/slots.ts textSlot).
 */
export function runLook(
  props: RunProps,
  styled: RunProps,
  scripts: readonly Script[] = LATIN,
  slot: LanguageSlot = "val",
): RunLook | null {
  const own = scripts.filter((s) => {
    const font = drawnIn(props, s);
    return font !== undefined && !sameFace(font, drawnIn(styled, s));
  });
  const out: { -readonly [K in keyof RunLook]: RunLook[K] } = { ...fontsOf(props, scripts, own) };
  const size = sizeOf(props.sz);
  if (size !== undefined && size !== sizeOf(styled.sz)) out.size = size;
  const color = colorOf(props.color);
  if (color !== colorOf(styled.color)) out.color = color ?? "auto";
  const highlight = highlightOf(props.highlight);
  if (highlight !== undefined && highlight !== highlightOf(styled.highlight))
    out.highlight = highlight;
  // A w:lang that is no tag, as "English", is no word of a line: a line that showed it could not be saved.
  const lang = langOf(props, slot) ?? "";
  if (LANGUAGE_TAG.test(lang) && lang.toLowerCase() !== (langOf(styled, slot) ?? "").toLowerCase())
    out.lang = lang;
  return Object.keys(out).length === 0 ? null : out;
}

/**
 * The look of a paragraph's mark, which words typed into it when it is empty take: `own`, the properties the mark
 * states; `shown`, those over its style's, `styled`. A font or size it states counts where its style gives the same.
 * `scripts`: those the document's words are written in.
 */
export function markLook(
  own: RunProps,
  shown: RunProps,
  styled: RunProps,
  scripts: readonly Script[] = LATIN,
): RunLook {
  if (!ownsFace(own)) return {};
  const size = sizeOf(shown.sz);
  return {
    ...runLook(shown, styled, []),
    ...(own.sz === undefined || size === undefined ? {} : { size }),
    ...fontsOf(
      shown,
      scripts,
      scripts.filter((s) => statesFont(own, s)),
    ),
  };
}

/** True when a run's own properties name a face property, the only runs whose face can differ from their styles'. */
export const ownsFace = (direct: RunProps): boolean =>
  direct.color !== undefined ||
  direct.sz !== undefined ||
  direct.font !== undefined ||
  direct.fonts !== undefined ||
  direct.highlight !== undefined ||
  direct.lang !== undefined ||
  direct.eastAsiaLang !== undefined ||
  direct.bidiLang !== undefined;

/** Each character style's effective properties under one paragraph style, read once. */
export class Styled {
  private readonly base: LookBase;
  private readonly memo = new Map<string, RunProps>();

  constructor(base: LookBase) {
    this.base = base;
  }

  of(rStyle: string | null): RunProps {
    const key = rStyle ?? "";
    const had = this.memo.get(key);
    if (had !== undefined) return had;
    const props = effectiveProps(this.base.sheet, this.base.pStyle, rStyle, {});
    this.memo.set(key, props);
    return props;
  }
}
