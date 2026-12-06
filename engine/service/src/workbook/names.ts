// Sheet names as Excel takes them: at most 31 characters, none of \ / ? * [ ]:, no apostrophe at an end, not empty,
// and no two the same in any case. A name that breaks a rule is mended; a duplicate gets " (2)", " (3)".
const FORBIDDEN = /[\\/?*[\]:]/gu;
const MAX = 31;

function mended(name: string): string {
  const clean = name
    .replace(FORBIDDEN, " ")
    .trim()
    .replace(/^'+|'+$/gu, "")
    .trim();
  return (clean === "" ? "Sheet" : clean).slice(0, MAX).trimEnd();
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
      name = `${base.slice(0, MAX - suffix.length).trimEnd()}${suffix}`;
    }
    taken.add(name.toLowerCase());
    out.push(name);
  }
  return out;
}
