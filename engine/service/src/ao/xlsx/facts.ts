// A sheet's facts in its folder file, each a `#` line a save does not write: its drop-down lists with their choices,
// merged blocks, conditional formats, a table and what feeds it, its filter, hidden rows and columns, protection, and
// what else it holds that ao keeps as it is. A model that cannot see a list types values off it, and one that cannot
// see a merge writes into it. The filter's line is the one a save writes: a new range moves it (filter-line.ts).
import { columnLetters, formatA1, parseA1, type Area } from "@agentic-office/types";
import { narrowColumns } from "../../core/regions/index.ts";
import type { SheetModel, Validation, WorkbookModel } from "../../core/sml/index.ts";
import { freeCells } from "../../core/sheet-ops/index.ts";
import { standInSaid } from "./cut.ts";
import { mergeCuts } from "./cut-merge.ts";
import { manyText, ruleGroups } from "./rule-groups.ts";
import { plainSpacesLine } from "./spaces.ts";
import { countedLines } from "./table-totals.ts";
import { shownText, typed } from "./text.ts";

/** A list's choices shown; past this many the rest are counted. */
const CHOICES = 30;
/** Merged blocks named one by one; past this many the rest are counted. */
const MERGES = 40;

const a1 = (r: Area): string => formatA1(r, null);
const counted = (xs: readonly string[], most: number): string =>
  xs.length <= most
    ? xs.join(", ")
    : `${xs.slice(0, most).join(", ")} and ${xs.length - most} more`;

/** The cells a list's formula names: a defined name's, or a range on this sheet or another. */
function listCells(model: WorkbookModel, sheet: SheetModel, formula: string): string[] | null {
  const text = formula.replace(/^=/u, "");
  const name = model.names.find((n) => n.name.toLowerCase() === text.toLowerCase());
  const ref = name?.refs[0];
  let target: { sheet: SheetModel | undefined; area: Area } | null = null;
  if (ref !== undefined && (ref.kind === "cell" || ref.kind === "range"))
    target = { sheet: model.sheets.find((s) => s.key === ref.sheet) ?? sheet, area: ref.range };
  else {
    const p = parseA1(text);
    if (p.ok)
      target = {
        sheet: p.sheet === null ? sheet : model.sheets.find((s) => s.name === p.sheet),
        area: p.range,
      };
  }
  if (target === null || target.sheet === undefined) return null;
  const out: string[] = [];
  for (let row = target.area.top; row <= target.area.bottom && row <= target.area.top + 500; row++)
    for (let col = target.area.left; col <= target.area.right; col++) {
      const c = target.sheet.cells.get(row, col);
      const t = c === undefined ? "" : shownText(c, model).replace(/^'/u, "");
      if (t !== "") out.push(t);
    }
  return out;
}

const OPERATORS: Readonly<Record<string, string>> = {
  between: "between",
  notBetween: "not between",
  equal: "equal to",
  notEqual: "not equal to",
  greaterThan: "greater than",
  lessThan: "less than",
  greaterThanOrEqual: "at least",
  lessThanOrEqual: "at most",
};

/** A list's choices: those typed into its rule, or what the cells it reads hold; null when those do not read. */
export const listChoices = (
  model: WorkbookModel,
  sheet: SheetModel,
  v: Validation,
): readonly string[] | null => v.listValues ?? listCells(model, sheet, v.formula1);

/**
 * What a validation lets its cells take, "takes one of: Yes, No"; null for one that takes anything. A list typed into
 * its rule shows every choice, so its line can be written back whole: Excel holds it to 255 characters.
 */
export function validationWords(
  model: WorkbookModel,
  sheet: SheetModel,
  v: Validation,
): string | null {
  if (v.type === "any") return null;
  if (v.type === "list") {
    const choices = listChoices(model, sheet, v);
    const from = v.listValues === null ? ` (from ${v.formula1.replace(/^=/u, "")})` : "";
    const most = v.listValues === null ? CHOICES : Infinity;
    return choices === null
      ? `takes a choice from the list ${v.formula1}`
      : `takes one of: ${counted(choices, most)}${from}`;
  }
  const op = OPERATORS[v.operator ?? "between"] ?? v.operator ?? "";
  const bounds = v.formula2 === null ? v.formula1 : `${v.formula1} and ${v.formula2}`;
  return `takes a ${v.type === "textLength" ? "text whose length is" : v.type} ${op} ${bounds}`.replaceAll(
    "  ",
    " ",
  );
}

function validationLine(model: WorkbookModel, sheet: SheetModel, v: Validation): string | null {
  const words = validationWords(model, sheet, v);
  return words === null ? null : `# ${v.at.map(a1).join(" ")} ${words}`;
}

/** "12, 14 to 16" for the hidden lines of one axis. */
function hiddenLines(
  lines: ReadonlyMap<number, { readonly hidden: boolean }>,
  name: (n: number) => string,
): string | null {
  const hidden = [...lines]
    .filter(([, p]) => p.hidden)
    .map(([n]) => n)
    .toSorted((a, b) => a - b);
  if (hidden.length === 0) return null;
  const runs: string[] = [];
  let start = hidden[0] ?? 0;
  for (let k = 1; k <= hidden.length; k++) {
    const [prev, n] = [hidden[k - 1] ?? 0, hidden[k]];
    if (n === prev + 1) continue;
    runs.push(start === prev ? name(start) : `${name(start)} to ${name(prev)}`);
    start = n ?? 0;
  }
  return counted(runs, 20);
}

function tableLines(model: WorkbookModel, sheet: SheetModel): string[] {
  return sheet.tables.map((t) => {
    const query =
      t.query === null
        ? ""
        : `, filled by a query: rows inserted inside it go with it, and its name ${t.query} follows`;
    return `# table ${t.name} on ${a1(t.range)}${t.totals ? ", with a totals row" : ""}${query}`;
  });
}

function keptLines(
  model: WorkbookModel,
  sheet: SheetModel,
  drawings: ReadonlyMap<string, string>,
): string[] {
  return model.kept
    .filter(
      (k) =>
        k.sheet === sheet.key && k.kind !== "chart" && k.kind !== "comments" && k.kind !== "vml",
    )
    .map((k) => {
      const holds = drawings.get(String(k.part));
      return `# kept as it is: ${k.description}${holds === undefined ? "" : ` (${holds})`}`;
    });
}

/** Columns too narrow for what they show, as Excel prints them: "B: 3 cells show ### (width 9, needs 12)". */
function narrowLine(model: WorkbookModel, sheet: SheetModel): string[] {
  const columns = narrowColumns(model, sheet);
  const narrow = columns.map((n) => {
    const what = [
      ...(n.cells > 0 ? [`${n.cells} show ###`] : []),
      ...(n.cut > n.further ? [`${n.cut - n.further} texts cut off by the next cell`] : []),
      ...(n.further > 0 ? [`${n.further} texts cut off by a filled cell past empty ones`] : []),
    ].join(", ");
    return `${columnLetters(n.col)} ${what} (width ${Math.round(n.width * 10) / 10}, needs ${n.needs})`;
  });
  const by = columns.find((n) => n.standIn !== null)?.standIn ?? null;
  const said = by === null ? "" : ` · ${standInSaid(by)}`;
  const merged = mergeCuts(model, sheet).map((x) => {
    const what = x.hashes ? "shows ###" : "text cut off";
    return `${formatA1(x.area, null)}, merged, ${what} (width ${Math.round(x.width * 10) / 10}, needs ${Math.ceil(x.need)})`;
  });
  narrow.push(...merged);
  return narrow.length === 0 ? [] : [`# too narrow in print: ${counted(narrow, 12)}${said}`];
}

/**
 * Texts that would be numbers but for a no-break space, as a number pasted from a web page ends in one: Excel reads no
 * number in the text. A second line gives, for each that reads as a number without the space, the cell's line that
 * writes that number.
 */
function noBreakLine(sheet: SheetModel): string[] {
  const at: string[] = [];
  const lines: string[] = [];
  for (const row of sheet.cells.rowNumbers())
    for (const c of sheet.cells.row(row)) {
      const s = c.input.kind === "text" ? c.input.s : "";
      if (!s.includes("\u00a0")) continue;
      const rest = s.replaceAll("\u00a0", "").replaceAll(",", "").trim();
      if (rest === "" || !Number.isFinite(Number(rest))) continue;
      const cell = `${columnLetters(c.at.col)}${c.at.row}`;
      const plain = s.replaceAll("\u00a0", "").trim();
      at.push(cell);
      if (typed(plain).kind === "value") lines.push(`\`${cell}: ${plain}\``);
    }
  if (at.length === 0) return [];
  return [
    `# text, not numbers, for a no-break space, \u00a0, in each: ${counted(at, 12)}`,
    ...(lines.length === 0
      ? []
      : [`# the line to add for each, which makes it a number: ${counted(lines, 12)}`]),
  ];
}

/** Fewer cells than this below the last value are a look's ordinary overhang, not what makes a file large. */
const LOOK_ONLY = 10_000;

/**
 * The cells below the sheet's last value that hold a look and nothing else, as a look pasted down a whole column
 * leaves: the sheet's first line counts cells with content, so this line is where the folder shows them.
 */
function lookOnlyLine(sheet: SheetModel): string[] {
  let [last, bottom] = [0, 0];
  for (const row of sheet.cells.rowNumbers()) {
    bottom = Math.max(bottom, row);
    for (const c of sheet.cells.row(row))
      if (c.input.kind !== "empty") {
        last = Math.max(last, row);
        break;
      }
  }
  let n = 0;
  for (const row of sheet.cells.rowNumbers())
    if (row > last) for (const _ of sheet.cells.row(row)) n++;
  if (n < LOOK_ONLY) return [];
  return [
    `# ${n.toLocaleString("en-US")} cells below row ${last} hold a look and no value, down to row ${bottom}: if nothing there is needed, \`delete rows ${last + 1} to ${bottom}\` takes them out of the file`,
  ];
}

/** What to write in place of a changed `#` line, by what the line says. */
const WAYS: readonly (readonly [RegExp, string])[] = [
  [
    /^conditional formats? on /u,
    "a conditional format is moved, grown, changed or removed on its `conditional` line in format.md, and a new one is a new line there",
  ],
  [
    /^[A-Z0-9:$ ]+ takes /u,
    "a validation is moved, grown or removed, and a list given other choices, on its `validation` line in format.md",
  ],
  [
    /^table /u,
    "a table grows with the rows written inside it, and `table` on a look line of format.md makes one",
  ],
  [
    /^filter buttons /u,
    "the filter's line takes a range alone, as `# filter buttons on A1:F80`, and the line taken out takes the buttons off",
  ],
  [/^charts: /u, "a chart is changed on its line in charts.md"],
  [
    /^too narrow in print: /u,
    "widen the column on its sheet's `widths` line in format.md, or give its cells `wrap`",
  ],
  [/^protected: /u, "the sheet is protected, and only the values of the cells its owner left open are written"],
  [/^frozen\b/iu, "a sheet is frozen on its line in book.md, as `1. Sales · frozen at A2`"],
  [/^kept as it is: /u, "ao keeps that part as it is and writes nothing on it"],
  // Last, so a fact above whose words hold "merge" keeps its own way.
  [/\b(?:un)?merg|\bsplit/iu, "cells are merged by `merge A1:D1` and parted by `unmerge A1:D1`, each on a line of its own"],
];

/**
 * Why a changed `#` line is not written, and what to write in its place; null for a line in the shape of no fact of
 * the file, the writer's own words, which ask for nothing.
 */
export function factRefusal(text: string): string | null {
  const t = text.replace(/^#+\s*/u, "");
  const way = WAYS.find(([re]) => re.test(t))?.[1];
  return way === undefined ? null : `a # line is not written: ${way}`;
}

/** Open places named in a protected sheet's line, at most. */
const OPEN = 12;
const protectedSaid = (free: readonly string[]): string =>
  free.length === 0
    ? "# protected: ao writes nothing on this sheet"
    : `# protected: only the values of the cells its owner left open are written, ${free.slice(0, OPEN).join(", ")}${free.length > OPEN ? ` and ${free.length - OPEN} more places` : ""}`;

/** The sheet's `#` lines after its first, in a fixed order; `drawings` says what each kept drawing holds. */
export function factLines(
  model: WorkbookModel,
  sheet: SheetModel,
  drawings: ReadonlyMap<string, string>,
): string[] {
  const rows = hiddenLines(sheet.rows, String);
  const cols = hiddenLines(sheet.cols, columnLetters);
  if (sheet.kind !== "worksheet") return [];
  return [
    ...(sheet.protected ? [protectedSaid(freeCells(model, sheet).map((a) => formatA1(a, null)))] : []),
    ...tableLines(model, sheet),
    ...countedLines(model, sheet),
    ...(sheet.autoFilter === null ? [] : [`# filter buttons on ${a1(sheet.autoFilter)}`]),
    ...sheet.validations.flatMap((v) => validationLine(model, sheet, v) ?? []),
    ...(sheet.merges.length === 0 ? [] : [`# merged: ${counted(sheet.merges.map(a1), MERGES)}`]),
    ...ruleGroups(sheet.conditional.map((c) => ({ areas: c.at, words: c.summary }))).map((g) =>
      g.length === 1
        ? `# conditional format on ${g[0]?.areas.map(a1).join(" ")}: ${g[0]?.words}`
        : `# conditional formats on ${manyText(g)}`,
    ),
    ...(rows === null ? [] : [`# hidden rows: ${rows}`]),
    ...(cols === null ? [] : [`# hidden columns: ${cols}`]),
    ...(sheet.charts.length === 0 ? [] : [`# charts: ${sheet.charts.length}, in charts.md`]),
    ...narrowLine(model, sheet),
    ...lookOnlyLine(sheet),
    ...noBreakLine(sheet),
    ...plainSpacesLine(sheet),
    ...keptLines(model, sheet, drawings),
  ];
}
