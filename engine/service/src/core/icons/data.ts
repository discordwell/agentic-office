// The icon table, generated from the lucide-static package at the version its JSON header gives (ISC licence, see
// NOTICE): maps of strings, one line per icon, so loading it is one cheap parse. The index is built on the first call.
import table from "./lucide.generated.json" with { type: "json" };

export interface IconRow {
  readonly name: string;
  /** Lucide's tags in its order, joined with ", ". */
  readonly tags: string;
  /** Each SVG element as path data on Lucide's 24 grid. */
  readonly paths: readonly string[];
}

export interface IconIndex {
  /** Every icon in Lucide's order. */
  readonly rows: readonly IconRow[];
  /** An icon by its name or by one of Lucide's older names for it. */
  readonly byName: ReadonlyMap<string, IconRow>;
  /** An icon's older names by its name. */
  readonly olderNames: ReadonlyMap<string, readonly string[]>;
}

function index(): IconIndex {
  const tags: Readonly<Record<string, string>> = table.tags;
  const paths: Readonly<Record<string, string>> = table.paths;
  const aliases: Readonly<Record<string, string>> = table.aliases;
  const rows = Object.entries(paths).map(([name, d]): IconRow => ({
    name,
    tags: tags[name] ?? "",
    paths: d.split(" | "),
  }));
  const byName = new Map(rows.map((row) => [row.name, row]));
  const olderNames = new Map<string, string[]>();
  for (const [alias, name] of Object.entries(aliases)) {
    const row = byName.get(name);
    if (row === undefined) continue;
    byName.set(alias, row);
    olderNames.set(name, [...(olderNames.get(name) ?? []), alias]);
  }
  return { rows, byName, olderNames };
}

let built: IconIndex | null = null;
export const iconIndex = (): IconIndex => (built ??= index());
