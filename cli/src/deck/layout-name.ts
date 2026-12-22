// The layout a slide's first line names: the deck's of that name, or the one whose name differs only in its capitals,
// its spaces or an & for an and, which the line is read as. Where none is meant, the deck's names are given to choose
// from.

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

const NAMED = 12;

export function noLayout(layouts: Layouts, name: string): string {
  const names = Object.keys(layouts);
  const more = names.length > NAMED ? ` and ${names.length - NAMED} more` : "";
  return `no layout is named "${name}": theme.md lists the layouts, ${names.slice(0, NAMED).map((l) => `"${l}"`).join(", ")}${more}`;
}
