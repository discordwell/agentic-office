// Words typed over a form's guidance whose line still writes the guidance's pale colour, [the answer]{colour 808080}: a
// line is taken at its word, so they are saved pale, and the receipt says so.
import { isGuidanceInk } from "../../../core/styles/guidance.ts";
import type { Alignment, Unit } from "./units.ts";

const isWord = (t: string): boolean => /[\p{L}\p{N}]/u.test(t);

/** The colour set by hand that all these units' words have; null where they have none or several. */
function inkOf(units: readonly Unit[]): string | null {
  const inks = new Set(units.filter((u) => isWord(u.ch) && u.atom === null).map((u) => u.look?.color ?? ""));
  const [ink] = inks;
  return inks.size === 1 && ink !== undefined && ink !== "" ? ink : null;
}

/** Whether most of three or more words in a guidance's colour gave way to others that the line writes in it too. */
export function keepsGuidance(a: Alignment): boolean {
  const ink = inkOf(a.base.units);
  if (ink === null || !isGuidanceInk(ink, "auto") || inkOf(a.now.units) !== ink) return false;
  const words = a.base.tokens.filter((t) => isWord(t.text)).length;
  const kept = a.pairs.filter(([b]) => isWord(a.base.tokens[b]?.text ?? "")).length;
  return words >= 3 && kept * 2 < words && a.now.tokens.some((t) => isWord(t.text));
}
