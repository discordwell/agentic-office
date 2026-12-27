// Columns of one sheet that are too narrow, said once: a row of headings that a script wrote is cut off in every column
// alike, and one line that names each column with the width it needs is what puts them right; or, where those widths
// together push columns onto a page more, one that asks for the texts wrapped. Of a long store to look things up in, only
// its headings: some of its texts are longer than their column as a matter of course. A column that is to be narrower for
// the print gets that one width in every line.
import type { Finding } from "@agentic-office/service/ao/check";
import { regionsOf } from "@agentic-office/service/core/regions";
import type { SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { parseA1 } from "@agentic-office/types";
import type { StillFault } from "../still-faults.ts";
import { listed } from "./book-places.ts";
import { upper } from "./say.ts";

/** Columns from which on they are one fault of their sheet: each needs a width of its own. */
const MANY = 2;
/** Columns whose widths are named; past this many they are counted. */
const COLUMNS = 26;
/** Widths named that are not asked for. */
const WIDTHS = 6;
/** Rows from which on a sheet is such a store. */
const STORE = 1000;
/** Cells named. */
const NAMED = 3;

const WIDTH = /^Width (\S+) shows .*?: set that width on (\w+)/u;
const WRAP = /^(?:Leave column \w+ at width \S+|Width \S+ holds \w+ longest word .*?: set that width on .*?),? and wrap .*?(?:: one line would take width (\S+), which (prints|can print) the sheet (on \d+ pages across, not \d+)(?:, with (.*))?)?$/u;
/** What a line on one column asks: a width for it, which shows its texts or holds them wrapped, or a wrap in the width it has. */
const ASKED = /^Width (\S+) (?:shows|holds) .*?: set that width on (\w+)/u;
/** One that asks for the width its longest word takes, and the texts wrapped in it. */
const WORD = /^Width (\S+) holds \w+ longest word .*?: set that width on (\w+)/u;
const LEFT = /^Leave column (\w+) at width (\S+) and (wrap (it|them).*?): one line would take width (\S+), which /u;
const HEIGHT_OFF = "take the height off";
const SEEN: Readonly<Record<string, string>> = { cut: "show their text cut off by the next cell", hashes: "show ###, not their values" };

/** The set-up that widths need with them, where one of the lines asks for it. */
const PAGES = /, and set the sheet to (?:one page|\d+ pages) wide .*?(?=, or wrap |, and wrap |$)/u;
const pagesWide = (fs: readonly StillFault[]): string => fs.flatMap((f) => PAGES.exec(f.fix)?.[0] ?? [])[0] ?? "";
const wrapThem = (fs: readonly StillFault[]): string => `wrap them${fs.some((f) => f.fix.includes(HEIGHT_OFF)) ? ` and ${HEIGHT_OFF} their rows` : ""}`;

/** The first of the widths, and how many more there are. */
function few(widths: readonly string[]): string {
  const rest = widths.length - WIDTHS;
  return rest > 0 ? `${widths.slice(0, WIDTHS).join(", ")} and ${rest} more` : listed(widths);
}
const inParts = (widths: string): string[] => widths.split(/, | and /u).filter((w) => w !== "");
/** What a line on one column asks, with the first alone of the widths that the others of its sheet would take. */
export function fewWidths(fix: string): string {
  const more = WRAP.exec(fix)?.[4];
  return more === undefined ? fix : `${fix.slice(0, -more.length)}${few(inParts(more))}`;
}

/** The columns of a sheet whose texts are to be wrapped, as their widths together make it print more pages across. */
function wraps(fs: readonly StillFault[]): string {
  const said = fs.map((f) => ({ at: /^[A-Z]+/u.exec(f.watch?.cells[0] ?? "")?.[0] ?? "", is: WRAP.exec(f.fix) }));
  const joint = said.find((x) => x.is?.[4] !== undefined) ?? said[0];
  const [, , prints = "", how = "", more] = joint?.is ?? [];
  const page = pagesWide(fs);
  const own = said.map((x) => `${x.at} ${x.is?.[1] ?? ""}`);
  const widths = [...new Set([...own, ...inParts(more ?? "")])];
  const words = fs.flatMap(({ fix }) => WORD.exec(fix)?.slice(1, 3).toReversed().join(" to ") ?? []);
  const others = words.length === fs.length ? "" : ", leave the others as wide as they are";
  const keep = words.length === 0 ? "Leave the columns as wide as they are" : `Set the width of column ${listed(words)}, which hold${words.length === 1 ? "s" : ""} ${words.length === 1 ? "its" : "their"} longest word${words.length === 1 ? "" : "s"}${page}${others}`;
  if (page !== "") return `${keep}, and ${wrapThem(fs)}`;
  return `${keep} and ${wrapThem(fs)}: one line would take ${few(widths)}, which ${prints === "prints" ? "print" : prints} the sheet ${how}`;
}

function gathered(fs: readonly StillFault[], seen: string): StillFault[] {
  const [first] = fs;
  const wrap = first !== undefined && WRAP.test(first.fix);
  if (first === undefined || fs.length < MANY) return fs.map((f) => ({ ...f, fix: fewWidths(f.fix) }));
  const cells = fs.flatMap((f) => f.watch?.cells ?? []);
  const widths = fs.map((f) => WIDTH.exec(f.fix) ?? []).map(([, width = "", column = ""], i) => `${i === 0 ? "column " : ""}${column} to ${width}`);
  const more = widths.length - COLUMNS;
  const orWrap = fs.every((f) => f.fix.includes(", or wrap ")) ? `, or ${wrapThem(fs)}` : "";
  const sheet = /^sheet "[^"]*"/u.exec(first.at)?.[0] ?? first.at;
  return [
    {
      ...first,
      key: `${first.key} and ${fs.length - 1} more`,
      at: `${sheet}, ${cells.slice(0, NAMED).join(", ")}${cells.length > NAMED ? ` and ${cells.length - NAMED} more` : ""}`,
      seen,
      fix: wrap ? wraps(fs) : `Set the width of ${widths.slice(0, COLUMNS).join(", ")}${more > 0 ? ` and so on for ${more} more` : ""}${pagesWide(fs)}${orWrap}`,
    },
  ];
}

/** Whether a fault is of texts cut in a store and none of them its heading. */
function inStore(model: WorkbookModel, { watch }: StillFault): boolean {
  const sheet = watch?.kind === "cut" ? model.sheets.find((s) => String(s.key) === watch.sheet) : undefined;
  if (watch === undefined || sheet === undefined || sheet.cells.rowNumbers().length <= STORE) return false;
  const heads = headsOf(model, sheet);
  return !watch.cells.some((c) => {
    const at = parseA1(c);
    return at.ok && heads.has(at.range.top);
  });
}
/** The rows of a sheet's headings, the first that holds something among them. */
const headsOf = (model: WorkbookModel, sheet: SheetModel): ReadonlySet<number> =>
  new Set([sheet.cells.rowNumbers()[0] ?? 1, ...regionsOf(sheet, model).flatMap((r) => r.headerRow ?? [])]);

/**
 * Two faults of one column, its figures and its heading, with the width that shows both: whoever sets the one after the
 * other would cut again what the first had shown. Figures take their width whatever the page, as nothing wraps them, so
 * a heading beside them is not to be wrapped in the old one.
 */
function oneWidth(faults: readonly StillFault[]): StillFault[] {
  const columnOf = (f: StillFault, column: string): string => `${f.watch?.sheet ?? ""} ${column}`;
  const widest = new Map<string, number>();
  for (const f of faults) {
    const [, width, column = ""] = ASKED.exec(f.fix) ?? [];
    if (width !== undefined) widest.set(columnOf(f, column), Math.max(Number(width), widest.get(columnOf(f, column)) ?? 0));
  }
  return faults.map((f) => {
    const [, asked] = ASKED.exec(f.fix)?.slice(1) ?? [];
    const [, column = "", now, wrap = "", them = "", line = ""] = LEFT.exec(f.fix) ?? [];
    const width = widest.get(columnOf(f, asked ?? column));
    if (width === undefined) return f;
    if (asked !== undefined) return { ...f, fix: f.fix.replace(/^Width \S+/u, `Width ${width}`) };
    return { ...f, fix: width >= Number(line) ? `Width ${width} shows ${them} whole (it is ${now}): set that width on ${column}, or ${wrap}` : `Set width ${width} on ${column}, as its figures take it, and ${wrap}: one line would take width ${line}` };
  });
}

const NARROWER = /\bmake columns? (.+?) wide(?: in "([^"]*)")? with the text wrapped/giu;
/** The width that a line on how a sheet prints gives a column, its texts wrapped, by sheet and column: `Loads J`. */
export const narrowedIn = (found: readonly Finding[]): ReadonlyMap<string, string> =>
  new Map(
    found.flatMap((f) =>
      [...f.fix.matchAll(NARROWER)].flatMap(([, columns = "", sheet = /^sheet "([^"]*)"/u.exec(f.at)?.[1] ?? ""]) =>
        [...columns.matchAll(/(\D+)([\d.]+)/gu)].flatMap(([, letters = "", width = ""]) => (letters.match(/\b[A-Z]{1,3}\b/gu) ?? []).map((c) => [`${sheet} ${c}`, width] as const)),
      ),
    ),
  );

/** A text cut off in such a column: another width for it would undo what the line on the print asks. */
function asPrinted(model: WorkbookModel, f: StillFault, narrowed: ReadonlyMap<string, string>): StillFault {
  const column = /^[A-Z]+/u.exec(f.watch?.cells[0] ?? "")?.[0] ?? "";
  const sheet = model.sheets.find((s) => String(s.key) === f.watch?.sheet)?.name ?? "";
  const width = f.watch?.kind === "cut" ? narrowed.get(`${sheet} ${column}`) : undefined;
  const wrap = LEFT.exec(f.fix)?.[3] ?? /, or (wrap .*)$/u.exec(f.fix)?.[1] ?? / and (wrap (?:it|them).*?)(?:: one line would take .*)?$/u.exec(f.fix)?.[1];
  return width === undefined || wrap === undefined ? f : { ...f, fix: `${upper(wrap)}, with column ${column} ${width} wide, as the line on how the sheet prints asks` };
}

/** The faults with the narrow columns of each sheet as one, in the place of the first. `narrowed`: the columns that are to be narrower for the print. */
export function columnsOnce(model: WorkbookModel, all: readonly StillFault[], narrowed: ReadonlyMap<string, string>): StillFault[] {
  const faults = oneWidth(all.filter((f) => !inStore(model, f))).map((f) => asPrinted(model, f, narrowed));
  const kindOf = (f: StillFault): string => {
    const kind = f.watch?.kind ?? "";
    const how = WIDTH.test(f.fix) ? "" : WRAP.test(f.fix) ? "wrap " : null;
    return SEEN[kind] !== undefined && how !== null ? `${how}${kind} ${f.watch?.sheet ?? ""}` : f.key;
  };
  return [...Map.groupBy(faults, kindOf).values()].flatMap((fs) => {
    const seen = SEEN[fs[0]?.watch?.kind ?? ""];
    return seen === undefined ? fs : gathered(fs, seen);
  });
}
