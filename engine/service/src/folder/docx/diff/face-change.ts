// What a face change asks of format_runs: each field that differs is set to its new value, or taken off with null,
// so its styles' value shows. A typeface is asked for all letters, or for those of one script where the others keep
// theirs, and a letter that shows the same typeface before and after is no change of it.
import type { RunLook } from "@agentic-office/contracts";
import { faceIn, faceKey, sameFace, SCRIPTS, scriptsShown, type Script, type ScriptFonts } from "@agentic-office/contracts/marks";
import { namesFont } from "../render/line-fonts.ts";

/** The format_runs fields a face change sets. */
export interface FaceFields {
  readonly color?: string | null;
  readonly highlight?: string | null;
  readonly font?: string | null;
  readonly fonts?: ScriptFonts;
  readonly size?: number | null;
  readonly language?: string | null;
}
type Fonts = Pick<FaceFields, "font" | "fonts">;
/** Each face field but the typefaces by the format_runs field that sets it. */
const FIELDS = [
  ["size", "size"],
  ["color", "color"],
  ["highlight", "highlight"],
  ["lang", "language"],
] as const;

/** The typefaces that take a text from look `a` to look `b`: one for all letters, else each script's that differs. */
function fontChange(a: RunLook, b: RunLook): Fonts {
  const changed = SCRIPTS.filter((s) => !sameFace(faceIn(a, s), faceIn(b, s)));
  if (changed.length === 0) return {};
  if (!namesFont(b)) return { font: null };
  if (b.font !== undefined && SCRIPTS.every((s) => sameFace(faceIn(b, s), b.font))) return { font: b.font };
  return { fonts: Object.fromEntries(changed.map((s) => [s, faceIn(b, s) ?? null])) };
}

/** The fields that take a text from face `was` to face `now`, or null when they show alike. */
export function faceChange(was: RunLook | undefined, now: RunLook | undefined): FaceFields | null {
  if (faceKey(was) === faceKey(now)) return null;
  const out: { -readonly [K in keyof FaceFields]: FaceFields[K] } = fontChange(was ?? {}, now ?? {});
  for (const [k, field] of FIELDS) {
    const [a, b] = [was?.[k], now?.[k]];
    const same =
      typeof a === "string" && typeof b === "string"
        ? a.toLowerCase() === b.toLowerCase()
        : a === b;
    if (same) continue;
    if (field === "size") out.size = typeof b === "number" ? b : null;
    else out[field] = typeof b === "string" ? b : null;
  }
  return Object.keys(out).length === 0 ? null : out;
}

/** The typeface a change asks for letters of a script; undefined where it asks none. */
const askedIn = (f: Fonts, s: Script): string | null | undefined =>
  f.fonts?.[s] === undefined ? f.font : f.fonts[s];

/** The scripts whose typefaces may draw a text: a sign of many scripts takes either's, a space the Latin one. */
function drawnBy(text: string): readonly Script[] {
  const shown = scriptsShown(text);
  return shown.length > 0 ? shown : text.trim() === "" ? ["latin"] : ["latin", "eastAsia"];
}

/** Whether change `f` sets the typeface of a letter of `text`; a space or a sign of many scripts shows none. */
export const touches = (f: Fonts, text: string): boolean => text.trim() !== "" && scriptsShown(text).some((s) => askedIn(f, s) !== undefined);

/**
 * What `was` to `now` changes on character `ch`, its typeface left out where it is drawn in the same one: the look of
 * a letter names the typefaces of the scripts beside it too.
 */
export function changeAt(ch: string, was: RunLook | undefined, now: RunLook | undefined): FaceFields | null {
  const change = faceChange(was, now);
  if (change === null) return null;
  const same = drawnBy(ch).every((s) => sameFace(faceIn(was, s), faceIn(now, s)));
  return same ? besideFonts(change) : change;
}

/** A change without the typefaces it asks; null where it asks nothing else. */
export function besideFonts(f: FaceFields | undefined): FaceFields | null {
  const { font: _font, fonts: _fonts, ...rest } = f ?? {};
  return Object.keys(rest).length === 0 ? null : rest;
}

/** Change `f`, that of its words `text`, less the typefaces of scripts they have no letter of. */
export function changeOf(f: FaceFields, text: string): FaceFields {
  if (f.fonts === undefined) return f;
  const { fonts, ...rest } = f;
  const scripts = drawnBy(text);
  const asked = scripts.map((s) => askedIn(f, s));
  const [first] = asked;
  if (first !== undefined && asked.every((x) => x === first)) return { ...rest, font: first };
  const named = scripts.flatMap((s) => (fonts[s] === undefined ? [] : [[s, fonts[s]] as const]));
  return { ...rest, ...(named.length === 0 ? {} : { fonts: Object.fromEntries(named) }) };
}
