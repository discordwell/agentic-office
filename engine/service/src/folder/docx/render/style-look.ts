// A paragraph style's look as the folder says it: its face and its paragraph look (look-words.ts), its own languages.
import type { Mark, RunLook } from "@agentic-office/contracts";
import { facesNamed, type Script } from "@agentic-office/contracts/marks";
import {
  borderOf,
  drawnIn,
  effectiveProps,
  marksOf,
  otherLanguages,
  SLOT_SCRIPT,
  styleParaProps,
  type LanguageSlot,
  type StyleSheet,
} from "../../../core/index.ts";
import { keptBy } from "../../../core/kept.ts";
import type { Fonts } from "./line-fonts.ts";
import { alignOf, type SpacingLook } from "./look-words.ts";

/** A style's face, then its paragraph look (look-words.ts). */
export interface StyleLook extends SpacingLook {
  readonly font: string | null;
  /** Its typeface for the letters of each script the document has, where those differ, `font` null then. */
  readonly fonts?: Fonts;
  /** Points. */
  readonly size: number | null;
  readonly marks: readonly Mark[];
  /** Its text colour, upper-case hex; null when automatic. */
  readonly color: string | null;
  /** The languages it carries of its own besides the document's, in w:lang's slot order (styles.ts). */
  readonly langs?: readonly string[];
}

/**
 * The look of the style `id` gives, with every style it is based on; null for the document's defaults alone.
 * `scripts`: those the document's words are written in.
 */
export function lookOf(
  sheet: StyleSheet,
  id: string | null,
  scripts: readonly Script[] = ["latin"],
): StyleLook {
  return looksOf(sheet, `${id ?? ""}\n${scripts.join()}`, () => lookAnew(sheet, id, scripts));
}
const looksOf = keptBy<StyleLook>();
const facesBy = keptBy<RunLook>();

function lookAnew(sheet: StyleSheet, id: string | null, scripts: readonly Script[]): StyleLook {
  const props = effectiveProps(sheet, id, null, {});
  const size = props.sz === undefined ? NaN : Number(props.sz) / 2;
  const para = styleParaProps(sheet, id);
  const auto = (para.lineRule ?? "auto") === "auto";
  const align = alignOf(para.align ?? "left");
  const { font, ...fonts } = facesNamed(scripts, (s) => drawnIn(props, s));
  return {
    font: font ?? null,
    ...(Object.keys(fonts).length === 0 ? {} : { fonts }),
    size: Number.isFinite(size) ? size : null,
    marks: marksOf(props),
    color:
      props.color === undefined || props.color.toLowerCase() === "auto"
        ? null
        : props.color.toUpperCase(),
    before: (para.before ?? 0) / 20,
    after: (para.after ?? 0) / 20,
    line: auto ? Math.round(((para.line ?? 240) / 240) * 100) / 100 : null,
    ...(para.close === true ? { close: true } : {}),
    keep: para.keepNext === true,
    pageBreak: para.pageBreak === true,
    lines: para.keepLines === true,
    align,
    ...(para.bidi === true ? { bidi: true } : {}),
    border: borderOf(para),
    fill: para.fill ?? "none",
  };
}

/**
 * A paragraph style's face: its font, one for each of `scripts` where those differ, size, colour and language, auto
 * left out.
 */
export function styleFace(
  sheet: StyleSheet,
  id: string | null,
  scripts: readonly Script[] = ["latin"],
): RunLook {
  return facesBy(sheet, `${id ?? ""}\n${scripts.join()}`, () => faceAnew(sheet, id, scripts));
}

function faceAnew(sheet: StyleSheet, id: string | null, scripts: readonly Script[]): RunLook {
  const look = lookOf(sheet, id);
  const props = effectiveProps(sheet, id, null, {});
  const { lang } = props;
  return {
    ...facesNamed(scripts, (s) => drawnIn(props, s)),
    ...(look.size === null ? {} : { size: look.size }),
    ...(look.color === null ? {} : { color: look.color }),
    ...(lang === undefined ? {} : { lang }),
  };
}

/**
 * A body style's look, read once per style name into `looks`, which styles.md shows, with the languages it carries of
 * its own in the slots the text uses (`slots`).
 */
export function styleLook(
  looks: Map<string, StyleLook>,
  sheet: StyleSheet,
  name: string,
  id: string | null,
  slots: readonly LanguageSlot[],
): StyleLook {
  const had = looks.get(name);
  if (had !== undefined) return had;
  const own = id === null ? undefined : sheet.byId.get(id)?.rPr;
  const langs = own === undefined ? [] : [...otherLanguages(own, sheet.defaults, slots).values()];
  const scripts = slots.map((s) => SLOT_SCRIPT[s]);
  const look = { ...lookOf(sheet, id, scripts), ...(langs.length === 0 ? {} : { langs }) };
  looks.set(name, look);
  return look;
}
