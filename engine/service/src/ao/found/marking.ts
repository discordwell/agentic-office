// The words in the header or footer of a page that say who may read it: "OFFICIAL", "Confidential", "Internal".
const MARK =
  /\b(?:un)?classified\b|\bclassifi[ée]e?\b|\bofficial(?:[ -]sensitive)?\b|\bconfidential(?:it[yé])?\b|\bconfidentiel(?:le)?\b|\brestricted\b|\btop secret\b|\bsecret\b|\bproprietary\b|\binternal (?:use|only)\b|\bprivate and\b|\bvertraulich\b|\bnur für den dienstgebrauch\b/iu;
/** "Internal" standing for itself between the parts of a line, and not in "Internal audit". */
const ALONE = /(?<=^|[|·•–—,;:/]\s*|\s-\s)internal(?=\s*(?:$|[|·•–—,;:/])|\s-\s)/iu;

export const isMark = (line: string): boolean => MARK.test(line);
/** The word that marks a line, as it stands there. */
export const markIn = (line: string): readonly string[] | null => (MARK.exec(line) ?? ALONE.exec(line))?.slice(0, 1) ?? null;
