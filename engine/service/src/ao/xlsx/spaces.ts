// The no-break space (U+00A0) of a workbook in its folder: ⍽, as a document's and a deck's folder show it, so that words
// quoted from a line are the words the file holds. The files on disk and what ao prints have the sign; everything
// between reads and writes the character, so the sign never goes into a workbook. A sign the file itself holds is \⍽.
// The sign for a line break in those folders, ↵, is read as one here too, though a sheet's file writes \n; one the file
// itself holds is \↵.
// On a sheet full of them, as an export is, those between two words show as plain spaces, which its facts say, but
// where they are all that tells two of the sheet's texts apart: that is why a lookup finds no match.
import { mayHold, type CellModel, type CellRows, type SheetModel, type WorkbookModel } from "../../core/sml/index.ts";

/** No-break spaces between words that a sheet shows as signs; past this many they show as plain spaces. */
const SIGNS = 200;

/** Text as the folder's files show it. */
export const withSigns = (text: string): string =>
  text.replace(/(\\*)([\u00a0⍽↵])/gu, (_, bars: string, c: string) =>
    c === "\u00a0" ? `${bars}${bars}⍽` : `${bars}${bars}\\${c}`,
  );

/** What a ↵ typed in one of the folder's files is read as: a sheet's line break, a space in a chart's line of words. */
const breakIn = (path: string): string => (path.startsWith("sheets/") ? "\\n" : path === "charts.md" ? " " : "↵");

/**
 * The text of the folder's file `path` with each sign as the character it stands for. The spaces typed to set a ↵ apart,
 * " ↵ ", go with it; several after it set the next line in.
 */
export const withoutSigns = (text: string, path: string): string =>
  text.replace(/(\\*)⍽|( *)(\\*)↵( (?! ))?/gu, (all, bars: string | undefined, left = "", own = "", right = "") => {
    const kept = (s: string): string => s.slice(0, Math.floor(s.length / 2));
    if (bars !== undefined) return `${kept(bars)}${bars.length % 2 === 1 ? "⍽" : "\u00a0"}`;
    if (own.length % 2 === 1) return `${left}${kept(own)}↵${right}`;
    const sign = breakIn(path);
    return sign === "↵" ? all : `${own === "" ? "" : left}${kept(own)}${sign}`;
  });

/** What ao says of a workbook, each no-break space as its sign, but in `name`, the file's own. */
export const saidWithSigns = (text: string, name: string): string =>
  text
    .split(name)
    .map((part) => part.replaceAll("\u00a0", "⍽"))
    .join(name);

const BETWEEN = /(?<=\S)\u00a0(?=\S)/gu;

/** The words a cell shows, "" for none. */
const wordsOf = (c: CellModel): string =>
  c.input.kind === "text" ? c.input.s : c.cached?.kind === "text" ? c.cached.s : "";

/** What a sheet full of no-break spaces shows as plain ones; null for a sheet that shows each. */
interface Full {
  readonly plain: number;
  /** Texts, with plain spaces, that the sheet also holds with others. */
  readonly apart: ReadonlySet<string>;
}
const known = new WeakMap<SheetModel, Full | null>();

const hasNoBreak = (p: CellRows): boolean => mayHold(p, "no-break spaces", (s) => s.includes("\u00a0"));
/** The rows of a sheet among which every text with a no-break space stands. */
export const rowsWithNoBreak = (sheet: SheetModel): number[] => sheet.cells.parts.flatMap((p) => (hasNoBreak(p) ? p.rowNumbers() : []));

function fullOf(sheet: SheetModel): Full | null {
  const had = known.get(sheet);
  if (had !== undefined) return had;
  const words = sheet.cells.parts.some(hasNoBreak) ? sheet.cells.rowNumbers().flatMap((r) => sheet.cells.row(r).map(wordsOf)) : [];
  const between = (s: string): number => s.match(BETWEEN)?.length ?? 0;
  const some = words.filter((s) => s.includes("\u00a0"));
  let full: Full | null = null;
  if (some.reduce((n, s) => n + between(s), 0) > SIGNS) {
    const plain = new Map(some.map((s) => [s.replace(BETWEEN, " "), s] as const));
    const apart = new Set(
      words.flatMap((s) => {
        const as = s.replace(BETWEEN, " ");
        const other = plain.get(as);
        return other === undefined || other === s ? [] : [as];
      }),
    );
    const shown = some.filter((s) => !apart.has(s.replace(BETWEEN, " ")));
    full = { plain: shown.reduce((n, s) => n + between(s), 0), apart };
  }
  known.set(sheet, full);
  return full;
}

/** A cell's words as its sheet shows them: those of a sheet full of no-break spaces with plain ones between words. */
export function shownWords(c: CellModel, model: WorkbookModel, words: string): string {
  if (!words.includes("\u00a0")) return words;
  const sheet = model.sheets.find((s) => s.key === c.at.sheet);
  const full = sheet === undefined ? null : fullOf(sheet);
  const plain = words.replace(BETWEEN, " ");
  return full === null || full.apart.has(plain) ? words : plain;
}

/** The sheet's fact line where it shows no-break spaces as plain ones; the file on disk has a sign for its last one. */
export function plainSpacesLine(sheet: SheetModel): string[] {
  const n = fullOf(sheet)?.plain ?? 0;
  return n === 0
    ? []
    : [
        `# ${n.toLocaleString("en-US")} no-break spaces between words show here as plain ones: a cell you rewrite takes the spaces you type, \u00a0 a no-break one`,
      ];
}
