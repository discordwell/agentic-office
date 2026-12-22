// A run's own face as the folder shows it: its font, size, colour and highlight where they differ from what its
// styles give, so a line can show and take a hand-set look. Colour 000000 reads as auto, which draws black.
// Its language too, where its styles give another: the one of the w:lang slot its text's script is checked by.
import type { RunLook } from "@agentic-office/contracts";
import { LANGUAGE_TAG } from "@agentic-office/contracts/marks";
import {
  effectiveProps,
  langOf,
  type LanguageSlot,
  type RunProps,
  type StyleSheet,
} from "../styles/index.ts";

/** What a run's face is compared with: its paragraph's style, with the run's character style. */
export interface LookBase {
  readonly sheet: StyleSheet;
  readonly pStyle: string | null;
}

const colorOf = (c: string | undefined): string | undefined => {
  const v = c?.toUpperCase();
  return v === undefined || v === "AUTO" || v === "000000" ? undefined : v;
};
const highlightOf = (h: string | undefined): string | undefined => (h === "none" ? undefined : h);
const sizeOf = (sz: string | undefined): number | undefined => {
  const n = sz === undefined ? NaN : Number(sz) / 2;
  return Number.isFinite(n) ? n : undefined;
};

/**
 * The face `props` gives that `styled` does not, or null when they show alike. `slot`: the w:lang slot whose language
 * checks the run's text (styles/slots.ts textSlot).
 */
export function runLook(
  props: RunProps,
  styled: RunProps,
  slot: LanguageSlot = "val",
): RunLook | null {
  const out: { -readonly [K in keyof RunLook]: RunLook[K] } = {};
  const font = props.font;
  if (font !== undefined && font.toLowerCase() !== (styled.font ?? "").toLowerCase())
    out.font = font;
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
 */
export function markLook(own: RunProps, shown: RunProps, styled: RunProps): RunLook {
  if (!ownsFace(own)) return {};
  const all = runLook(shown, {}) ?? {};
  return {
    ...runLook(shown, styled),
    ...(own.sz === undefined || all.size === undefined ? {} : { size: all.size }),
    ...((own.font ?? own.fonts) === undefined || all.font === undefined ? {} : { font: all.font }),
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
