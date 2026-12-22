// The layout a slide's first line names: the deck's of that name, or the one whose name differs only in its capitals,
// its spaces or an & for an and, which the line is read as. A new slide's that names none, `# slide`, is the one that
// holds the places its lines name and the fewest others. Where none is meant, the deck's names are given to choose from.
import type { Noted } from "./change.ts";
import { COMES } from "./comes.ts";
import type { DeckBase } from "./folder.ts";

type Layouts = Readonly<Record<string, readonly string[]>>;

const fold = (name: string): string =>
  name.toLowerCase().replaceAll("&", "and").replaceAll("+", "and").replace(/[^\p{L}\p{N}]/gu, "");

/** The deck's own name for `name`; `name` itself where the deck has no such layout, or two of them. */
function layoutName(layouts: Layouts, name: string): string {
  if (layouts[name] !== undefined) return name;
  const near = Object.keys(layouts).filter((l) => fold(l) === fold(name));
  return near.length === 1 ? (near[0] ?? name) : name;
}

const HEAD_LAYOUT = /^(\s*#[^\n]*\blayout ")([^"\n]*)(")/u;

/** Each slide's file with its first line naming the layout as the deck does. */
export const layoutsRead = (layouts: Layouts, files: ReadonlyMap<string, string>): ReadonlyMap<string, string> =>
  new Map(
    [...files].map(([file, text]) => [
      file,
      file.startsWith("slides/")
        ? text.replace(HEAD_LAYOUT, (_, open: string, name: string, close: string) => `${open}${layoutName(layouts, name)}${close}`)
        : text,
    ]),
  );

const BARE_HEAD = /^(\s*#\s*slide)(?: \d+)?\s*$/imu;
const PLACE = /^([A-Za-z][\w ]*?)(?: · [^:\n]*)?:/gmu;

/** The deck's layout with a place for each of `named` and the fewest others, the first of those alike; null where none has. */
function layoutFor(layouts: Layouts, named: readonly string[]): string | null {
  const fits = Object.entries(layouts)
    .filter(([, places]) => named.length > 0 && named.every((n) => places.includes(n)))
    .map(([name, places]) => ({ name, more: places.filter((x) => !COMES.has(x)).length }));
  return fits.toSorted((a, b) => a.more - b.more)[0]?.name ?? null;
}

/** Each new slide's file whose first line names no layout with the one its lines ask for, and what is said of it. */
export function layoutsGiven(base: DeckBase, files: ReadonlyMap<string, string>): { readonly files: ReadonlyMap<string, string>; readonly noted: readonly Noted[] } {
  const out = new Map(files);
  const noted: Noted[] = [];
  const places = new Set(Object.values(base.layouts).flat());
  for (const [file, text] of files) {
    if (!file.startsWith("slides/") || file in base.files || !BARE_HEAD.test(text.trimStart().split("\n")[0] ?? "")) continue;
    const named = [...new Set([...text.matchAll(PLACE)].flatMap((m) => ((n) => (places.has(n) ? [n] : []))((m[1] ?? "").toLowerCase())))];
    const layout = layoutFor(base.layouts, named);
    if (layout === null) continue;
    out.set(file, text.replace(BARE_HEAD, (_, head: string) => `${head} · layout "${layout}"`));
    noted.push({ at: { file, line: 1 }, note: `names no layout: read as \`layout "${layout}"\`, which has its ${named.join(" and ")}` });
  }
  return { files: out, noted };
}

const NAMED = 12;

export function noLayout(layouts: Layouts, name: string): string {
  const names = Object.keys(layouts);
  const more = names.length > NAMED ? ` and ${names.length - NAMED} more` : "";
  return `no layout is named "${name}": theme.md lists the layouts, ${names.slice(0, NAMED).map((l) => `"${l}"`).join(", ")}${more}`;
}
