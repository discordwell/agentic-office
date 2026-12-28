// Sheet names as Excel takes them: at most 31 characters, none of \ / ? * [ ]:, no apostrophe at an end, not empty,
// no sign that does not show, and no two the same in any case. A name that breaks a rule is mended; a duplicate gets " (2)", " (3)".
const FORBIDDEN = /[\\/?*[\]:\p{Cc}\uFFFE\uFFFF]/gu;
const MAX = 31;

/** The first `most` of a text's characters as Excel counts them, no sign cut in two. */
const cut = (text: string, most: number): string => text.slice(0, most).replace(/[\uD800-\uDBFF]$/u, "").trimEnd();

function mended(name: string): string {
  const clean = name
    .replace(FORBIDDEN, " ")
    .trim()
    .replace(/^'+|'+$/gu, "")
    .trim();
  return cut(clean === "" ? "Sheet" : clean, MAX);
}

/** Each sheet's tab name, in order. */
export function sheetNames(names: readonly string[]): string[] {
  const taken = new Set<string>();
  const out: string[] = [];
  for (const raw of names) {
    const base = mended(raw);
    let name = base;
    for (let n = 2; taken.has(name.toLowerCase()); n++) {
      const suffix = ` (${n})`;
      name = `${cut(base, MAX - suffix.length)}${suffix}`;
    }
    taken.add(name.toLowerCase());
    out.push(name);
  }
  return out;
}
