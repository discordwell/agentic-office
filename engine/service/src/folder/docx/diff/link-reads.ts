// A link whose words a save changed so that they read as a web address other than the one the link opens: the line
// saves, since a save cannot change a link's address here, and the receipt says the link now misleads.
import { textOf, type Unit } from "./units.ts";

const ADDRESS = /^(?:https?:\/\/)?(?:www\.)?((?:[a-z0-9-]+\.)+[a-z]{2,})(?::\d+)?(?:[/?#]\S*)?$/iu;

/** The host that words or an address name, lower case and without "www."; null where they read as no web address. */
function hostOf(text: string): string | null {
  return ADDRESS.exec(text.trim())?.[1]?.toLowerCase() ?? null;
}

/** Each run of a line's words under one link: its address and its words. */
function linkRuns(units: readonly Unit[]): { readonly link: string; readonly text: string }[] {
  const out: { link: string; units: Unit[] }[] = [];
  let last: string | null = null;
  for (const u of units) {
    const run = out.at(-1);
    if (u.link !== null && u.link === last && run !== undefined) run.units.push(u);
    else if (u.link !== null) out.push({ link: u.link, units: [u] });
    last = u.link;
  }
  return out.map((r) => ({ link: r.link, text: textOf(r.units) }));
}

/** Whether a link of the line, as `after` has it and `base` did not, reads as a web address other than it opens. */
export function readsOther(base: readonly Unit[], after: readonly Unit[]): boolean {
  const had = new Set(linkRuns(base).map((r) => `${r.link}\n${r.text}`));
  return linkRuns(after).some((r) => {
    const shown = hostOf(r.text);
    const opens = hostOf(r.link);
    return !had.has(`${r.link}\n${r.text}`) && shown !== null && opens !== null && shown !== opens;
  });
}
