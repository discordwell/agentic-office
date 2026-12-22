// What two readings of one properties element differ in, as a format change's ↳ line says it: "left → centered" where
// the folder has words for the value, else the property's name among those changed.
import { children, elementRange, type Named } from "../../../core/index.ts";

/** What a format change changes: each value as it was and as it is, and the properties told by name alone. */
export interface Changed {
  readonly turns: readonly string[];
  readonly names: readonly string[];
}

/** "was → now" after the property's name, where one is needed; nothing for two that read alike. */
export const turn = (was: string, now: string, lead = ""): string[] =>
  was === now ? [] : [`${lead === "" ? "" : `${lead} `}${was} → ${now}`];
export const onOff = (was: boolean | undefined, now: boolean | undefined, lead: string): string[] =>
  turn(was === true ? "on" : "off", now === true ? "on" : "off", lead);

function sourceOf(n: Named, el: number): Map<string, string> {
  const out = new Map<string, string>();
  if (el < 0) return out;
  for (const c of children(n, el)) {
    const r = elementRange(n.t, c);
    const name = n.name[c] ?? "";
    out.set(name, `${out.get(name) ?? ""}${n.t.source.slice(r.from, r.to).trim()}`);
  }
  return out;
}

/** What a properties element holds that is no property: the change itself, a mark's or a row's own revision. */
const NOT_PROPERTIES =
  /^w:(?:[A-Za-z]+Change|ins|del|moveFrom|moveTo|cellIns|cellDel|cellMerge|headerReference|footerReference)$/u;

/** The properties `now` and `was`, two elements of one part (-1: none), state differently. */
export function differing(n: Named, now: number, was: number): string[] {
  const [a, b] = [sourceOf(n, now), sourceOf(n, was)];
  return [...new Set([...b.keys(), ...a.keys()])].filter(
    (name) => !NOT_PROPERTIES.test(name) && a.get(name) !== b.get(name),
  );
}

/**
 * The names of the properties that differ and that no turn tells: `names` gives each its words, `told` those the
 * turns are read from.
 */
export function named(
  differ: readonly string[],
  names: Readonly<Record<string, string>>,
  told: ReadonlySet<string> = new Set(),
): string[] {
  return [
    ...new Set(differ.filter((d) => !told.has(d)).map((d) => names[d] ?? "other formatting")),
  ];
}

/** The change in words, "left → centered · changed: tab stops". */
export function changedWords(c: Changed): string {
  const names = c.names.length === 0 ? [] : [`changed: ${c.names.join(", ")}`];
  const all = [...new Set(c.turns), ...names];
  return all.length === 0 ? "nothing that shows here" : all.join(" · ");
}
