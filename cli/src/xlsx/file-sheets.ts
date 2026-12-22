// A file under sheets/ that no line of book.md names is a sheet all the same: a new one is made at the end of the tabs,
// and a sheet's own file moved to a new name renames its sheet. Both are read as the line of book.md that asks for it,
// so that a name no sheet can take is refused as on that line, and what is said of it names the file.
import { linesOf, type Held, type Problem, type SheetEdit } from "@agentic-office/service/ao/xlsx";
import { sheetPath, type WorkbookLayout } from "./layout.ts";
import { sheetFiles, type Now } from "./sheet-files.ts";

export interface BookRead {
  /** book.md with a line for each such file; null where neither it nor any such file changed. */
  readonly text: string | null;
  /** The name of the sheet a file is of: the one a line gives where the two differ, as `A|B` and sheets/A_B.md do. */
  readonly nameOf: (path: string) => string;
  /** Why a file is no sheet's: its name is that of another sheet's file but for its capitals; null for any other. */
  readonly notRead: (path: string) => string | null;
  /** The files whose new names rename their sheets, with no line of the agent's that says so. */
  readonly byFile: ReadonlySet<string>;
  /** Whether a line of book.md, by its number, is one this reading gave it. */
  readonly given: (line: number) => boolean;
  /** Whose the line is that this reading gave book.md: the file's, where no line of the agent's says it. */
  readonly asked: <T extends SheetEdit | Problem>(x: T) => T;
}

const SHEET = /^sheets\/([^/]+)\.md$/u;
const fold = (path: string): string => path.toLowerCase();

export function bookRead(layout: WorkbookLayout, changed: readonly string[], now: Now): BookRead {
  const own = changed.includes("book.md") ? now("book.md") : null;
  const laid = layout.files.get("book.md")?.text ?? "";
  const lines = (own ?? laid).replace(/\n$/u, "").split("\n");
  const named = linesNamed(lines.join("\n"));
  const names = new Map(named.map((n) => [fold(sheetPath(n)), n] as const));
  const nameOf = (path: string): string => names.get(fold(path)) ?? SHEET.exec(path)?.[1] ?? path;
  const loose = changed.filter(
    (path) => SHEET.test(path) && !layout.sheets.has(path) && !names.has(fold(path)) && now(path) !== null,
  );
  const files = sheetFiles(layout, now);
  const byFile = new Set<string>();
  const asks = new Map<number, { readonly file: string; readonly after: string }>();
  for (const file of loose) {
    const to = nameOf(file);
    const was = layout.book.filter(
      (b) => named.includes(b.name) && now(sheetPath(b.name)) === null && files.says(b.name, to) === "moved",
    );
    const [one] = was;
    const at = one === undefined || was.length > 1 ? -1 : lines.findIndex((l) => startsWithName(l, one.n, one.name));
    if (one !== undefined && at >= 0) {
      lines[at] = `${one.n}. ${to}${(lines[at] ?? "").slice(`${one.n}. ${one.name}`.length)}`;
      byFile.add(file);
      asks.set(at + 1, { file, after: `sheet ${one.name} renamed to ${to}, as its file was` });
    } else asks.set(lines.push(to), { file, after: `sheet ${to} added at the end of the tabs` });
  }
  return {
    text: own === null && loose.length === 0 ? null : `${lines.join("\n")}\n`,
    nameOf,
    byFile,
    notRead: (path) => {
      const has = layout.sheets.has(path) ? undefined : layout.book.find((b) => fold(sheetPath(b.name)) === fold(path));
      return has === undefined || !named.includes(has.name)
        ? null
        : `the cells of ${has.name} are in ${sheetPath(has.name)}, and a new sheet's name differs in more than its capitals: write its lines there, or give this file another name`;
    },
    given: (line) => asks.has(line),
    asked: (x) => told(x, asks),
  };
}

const startsWithName = (line: string, n: number, name: string): boolean =>
  line === `${n}. ${name}` || line.startsWith(`${n}. ${name} · `);

/** Every name a line gives, a line that is refused for its other words too. */
function linesNamed(text: string): string[] {
  const held: Held[] = [];
  const read = linesOf(text, [], held);
  return [...read, ...held].map((l) => l.name);
}

function told<T extends SheetEdit | Problem>(
  x: T,
  asks: ReadonlyMap<number, { readonly file: string; readonly after: string }>,
): T {
  if ("why" in x) {
    const ask = x.file === "book.md" ? asks.get(x.line ?? 0) : undefined;
    return ask === undefined ? x : { ...x, file: ask.file, line: null, why: `${x.why}: give the file such a name` };
  }
  const ask = x.from.file === "book.md" ? asks.get(x.from.lines[0] ?? 0) : undefined;
  return ask === undefined ? x : { ...x, from: { ...x.from, file: ask.file, lines: [], before: "", after: ask.after } };
}
