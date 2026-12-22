// Which of w:rFonts' slots a run's letters are drawn with (ECMA-376 Part 1, 17.3.2.26), the typeface a run shows for
// each script, and the slots a format sets: those of the letters it is asked for, every other keeping what it states.
import {
  facesNamed,
  faceWords,
  sameFace,
  SCRIPTS,
  scriptsIn,
  scriptsShown,
  type Script,
  type ScriptFonts,
} from "@agentic-office/contracts/marks";
import type { LanguageSlot } from "./slots.ts";
import { FONT_SLOTS, type FontRef, type FontSlot, type RunProps } from "./props.ts";

/** The typefaces a format asks for: `font` for every letter of its words, `fonts` for one script's alone. */
export interface FontsAsked {
  readonly font?: string | null;
  readonly fonts?: ScriptFonts;
}
/** A run's words as its slots see them; null where no words tell, as on a paragraph's mark, which any may follow. */
export type RunWords = { readonly text: string; readonly props: RunProps } | null;

/** The script whose letters each slot of w:lang checks. */
export const SLOT_SCRIPT: Readonly<Record<LanguageSlot, Script>> = {
  val: "latin",
  eastAsia: "eastAsia",
  bidi: "complex",
};
const LATIN: readonly FontSlot[] = ["ascii", "hAnsi"];
const faceOf = (ref: FontRef | undefined): string | undefined =>
  ref !== undefined && "face" in ref ? ref.face : undefined;

/** The typeface effective properties draw letters of a script in; undefined where the file names none. */
export const drawnIn = (p: RunProps, script: Script): string | undefined =>
  script === "latin" ? p.font : faceOf(p.fonts?.[script === "eastAsia" ? "eastAsia" : "cs"]);

/** The typeface letters of each script are drawn in. */
export type Faces = Readonly<Partial<Record<Script, string>>>;
export const facesDrawn = (p: RunProps): Faces =>
  Object.fromEntries(
    SCRIPTS.flatMap((s) => {
      const face = drawnIn(p, s);
      return face === undefined ? [] : [[s, face]];
    }),
  );

/** The typefaces of letters of `scripts` in words: one where they share it, else each script's; null for none. */
export function fontsSaid(faces: Faces, scripts: readonly Script[]): string | null {
  const named = facesNamed(scripts, (s) => faces[s]);
  return named.font ?? (Object.keys(named).length === 0 ? null : faceWords(named).join(", "));
}
/** The typefaces `text` is drawn in, in words. */
export function facesSaid(faces: Faces, text: string): string | null {
  const shown = scriptsShown(text);
  return fontsSaid(faces, shown.length === 0 ? ["latin"] : shown);
}

/** Whether properties state a typeface for letters of a script, a theme's included. */
export const statesFont = (p: RunProps, script: Script): boolean =>
  (script === "latin" ? LATIN : [script === "eastAsia" ? ("eastAsia" as const) : ("cs" as const)]).some(
    (slot) => p.fonts?.[slot] !== undefined,
  );

/** The scripts whose typefaces draw a run's words. */
const scriptsOf = (words: RunWords): readonly Script[] =>
  words === null ? SCRIPTS : scriptsIn(words.text, words.props);

/**
 * The slots that draw letters of `script` among `words`. Word draws a complex script's letters in the Latin typeface
 * where the run is not marked as complex (w:cs, w:rtl), so both are theirs there.
 */
function slotsOf(script: Script, words: RunWords, scripts: readonly Script[]): readonly FontSlot[] {
  if (script === "latin") return LATIN;
  if (script === "eastAsia") return ["eastAsia"];
  const marked = words?.props.complex === true || scripts.includes("latin");
  return marked ? ["cs"] : [...LATIN, "cs"];
}

/** Each slot a format sets on a run of `words`, with its typeface, or null to take the run's own off. */
export function slotsAsked(asked: FontsAsked, words: RunWords): Map<FontSlot, string | null> {
  const out = new Map<FontSlot, string | null>();
  if (asked.font === null) for (const slot of FONT_SLOTS) out.set(slot, null);
  const scripts = scriptsOf(words);
  for (const s of scripts) {
    const to = asked.fonts?.[s] ?? (asked.fonts?.[s] === null ? null : asked.font);
    if (to !== undefined) for (const slot of slotsOf(s, words, scripts)) out.set(slot, to);
  }
  return out;
}

/** Effective properties with the typefaces a style is given, in each slot it sets. */
export function withFaces(p: RunProps, asked: FontsAsked): RunProps {
  const set = [...slotsAsked(asked, null)].flatMap(([slot, to]) => (to === null ? [] : [[slot, { face: to }] as const]));
  if (set.length === 0) return p;
  const fonts: RunProps["fonts"] = { ...p.fonts, ...Object.fromEntries(set) };
  const latin = faceOf(fonts.ascii) ?? p.font;
  return { ...p, fonts, ...(latin === undefined ? {} : { font: latin }) };
}

/**
 * Whether a run's own properties hold the typefaces asked: in each slot its letters are drawn with, or none where null
 * is asked. A theme font wins over a name beside it in Word, so a slot that states one holds no name.
 */
export function holdsFonts(direct: RunProps, asked: FontsAsked, words: RunWords): boolean {
  const own = (slot: FontSlot): boolean => direct.fonts?.[slot] !== undefined;
  const wants = [...slotsAsked(asked, words)];
  const told = wants.filter(([slot, to]) => words !== null || to === null || LATIN.includes(slot) || own(slot));
  return told.every(([slot, to]) =>
    to === null ? !own(slot) : own(slot) && sameFace(faceOf(direct.fonts?.[slot]), to),
  );
}

/** Slots that go with the ones set though they draw none of the words, where they held the same typeface or none. */
const ALONG: readonly (readonly [set: FontSlot, along: readonly FontSlot[], stated: boolean])[] = [
  ["eastAsia", LATIN, true],
  ["ascii", ["cs"], false],
];

/**
 * `asked` with the slots that go along: a run whose Latin letters were in its East Asian typeface stays in one, and the
 * complex scripts' typeface goes with the Latin one, as Word sets it. `had`: what a slot held, a name or a theme's.
 */
export function withAlong(
  asked: ReadonlyMap<FontSlot, string | null>,
  had: (slot: FontSlot) => string | undefined,
): Map<FontSlot, string | null> {
  const out = new Map(asked);
  for (const [set, along, stated] of ALONG) {
    const to = asked.get(set);
    if (typeof to !== "string") continue;
    for (const slot of along)
      if (!asked.has(slot) && (had(slot) === undefined ? !stated : sameFace(had(slot), had(set)))) out.set(slot, to);
  }
  return out;
}
