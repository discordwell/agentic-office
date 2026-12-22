// The version a document gives itself: in its title, its header, a property or a labelled line; and the words of labels
// and headings that speak of versions, their dates and their changes.
import { labelOf, type Place } from "./places.ts";

const VERSIONS =
  "version|vers\\.|rev\\.|revision|issue|edition|ausgabe|fassung|versie|versión|versione|versão|utgave|udgave|utgåva|wersja|révision|revisión|revisione|revisão|revisie|revisjon";
/** What a version is called before its number: a draft is one too, "draft 3". */
export const NAMES: string = `${VERSIONS}|draft|entwurf|borrador|rascunho|bozza|utkast|udkast`;
export const VERSION: RegExp = new RegExp(`(?<!\\p{L})(?:${VERSIONS}|rev|ver)(?!\\p{L})`, "iu");
export const DATED: RegExp = /(?<!\p{L})(?:date|dated|datum|fecha|data|dato|when)(?!\p{L})/iu;
export const CHANGED: RegExp =
  /(?:chang|amend|modifi|änder|ændr|endr|ändr|wijzig|cambio|alteraç|zmian|histor|verlauf|updates?(?!\p{L}))/iu;

/** What a label names of the whole document: its date, its version, whom or what it is for. */
const WHOLE =
  /^(?:issued?|stand|as of|(?:last )?(?:updated|revised|reviewed)|client|customer|project|company|title|prepared for|kunde|auftraggeber|projekt|projet|cliente|proyecto|projeto|progetto|klant|kund|klient|mise à jour)(?!\p{L})/iu;
export const ofWhole = (label: string): boolean =>
  WHOLE.test(label) ||
  (/^\P{L}*\p{L}+(?: \p{L}+)?\P{L}*$/u.test(label) && (VERSION.test(label) || DATED.test(label)));

/** The version a document gives itself: its number or letter as written, less a "v". */
export interface VersionIn {
  readonly k: "version";
  readonly text: string;
  readonly at: number;
}

export const NUMBER = "(?:\\d+(?:\\.\\d+)*[a-z]?|\\p{Lu}\\d{0,2})(?![\\p{L}\\p{N}]|[.,]\\p{N})";
const NAMED = new RegExp(
  `(?<![\\p{L}\\p{N}])(?:(?:${NAMES}|rev|ver)(?: (?:no|nr|number|nummer)\\.?)?:? ?v?|v\\.? ?(?=\\d+\\.\\d))(?<n>${NUMBER})`,
  "giu",
);
const LABEL = new RegExp(`^(?:document |current |this )?(?:${NAMES}|rev|ver)(?: (?:no\\.?|nr\\.?|number))?$`, "iu");

/** The version a place gives as the document's own: in a title, a header or a property, under its label, or as a line's first words. */
export function versionIn(p: Place): VersionIn | null {
  const label = labelOf(p);
  if (label !== null && LABEL.test(label.trim())) {
    const at = p.label === undefined ? p.text.indexOf(label) + label.length : 0;
    const m = new RegExp(`^[\\s|:]*v?(?<n>${NUMBER})`, "du").exec(p.text.slice(at));
    const span = m?.indices?.groups?.["n"];
    return m === null || span === undefined ? null : { k: "version", text: m.groups?.["n"] ?? "", at: at + span[0] };
  }
  const wide = p.kind === "running" || p.kind === "head" || p.kind === "unseen";
  for (const m of p.text.matchAll(NAMED)) {
    const n = m.groups?.["n"] ?? "";
    // "Issue of" and "version a" name none.
    if (n !== n.toUpperCase() && !/\d/u.test(n)) continue;
    return wide || (p.kind === "line" && m.index < 3) ? { k: "version", text: n, at: m.index + m[0].length - n.length } : null;
  }
  return null;
}
