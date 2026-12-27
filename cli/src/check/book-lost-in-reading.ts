// What a script loses as it reads a list, or an old sheet, and writes its values into a workbook: the zeros that a code
// begins with ("00412" is 412), the day and the month where they are read the other way round, the answers "None" and
// "NA", which pandas takes for no value, the point that parts thousands ("1.234" is 1.234), and a column of numbers with a gap, whose
// texts are "101.0" then. Each is known by the
// column of the same heading that the values came from, and shows as nothing wrong in the workbook itself.
import type { Finding } from "@agentic-office/service/ao/check";
import { shownText } from "@agentic-office/service/core/regions";
import { formatKind, type CellModel, type WorkbookModel } from "@agentic-office/service/core/sml";
import { codeOf } from "./book-columns.ts";
import { cellsOn, listed } from "./book-places.ts";
import { figuresAsTexts } from "./book-text-figures.ts";
import { givenColumns, givenLists, headingKey, tableColumns, written, type GivenColumn, type TableColumn } from "./given-columns.ts";
import type { BookLook } from "./parts.ts";

/** A column, with those under its heading in the files its values may come from. */
interface Column extends TableColumn {
  readonly given: readonly GivenColumn[];
}
/** A value that went wrong: its row, as it was written and as it is, and the list that writes it, null for the workbook as it was. */
interface Lost {
  readonly row: number;
  readonly was: string;
  readonly is: string;
  readonly list: string | null;
}
interface Wrong<L extends Lost = Lost> {
  readonly column: Column;
  readonly lost: readonly L[];
}

/** Values of a column that went the same way, for none of them to be so by chance. */
const SEVERAL = 2;
const kindsOf = (lost: readonly Lost[]): number => new Set(lost.map((l) => l.was)).size;

const CODE = /^0\d{2,}$/u;
/** A code that is known by itself. */
const LONG = 5;
/** A heading over figures, which some programs write with zeros before them. */
const AMOUNT = /\b(?:qty|quantit\w*|amounts?|units?|prices?|totals?|counts?|hours?|balances?|values?|stock|anzahl|menge|betrag|preis|montant|prix)\b/iu;

/**
 * The codes of a column that stand without the zeros they begin with, as numbers or as digits. Where its other numbers
 * have fewer digits than the codes, it writes them so: one of another sheet's was brought into its form.
 */
function lostZeros(model: WorkbookModel, { heading, given, cells, top }: Column): Lost[] {
  if (AMOUNT.test(heading)) return [];
  const all = given.flatMap(({ raws, list }) => raws().map((was) => ({ was, list })));
  const codes = new Map(all.filter(({ was }) => CODE.test(was) && Number(was) > 0).map((v) => [String(Number(v.was)), v] as const));
  if (codes.size === 0) return [];
  const plain = new Set(all.map(({ was }) => was));
  const others: string[] = [];
  const lost = cells().flatMap((c, k): Lost[] => {
    if (c === null || c.formula !== null) return [];
    const is = shownText(c, model).shown.trim();
    const code = plain.has(is) ? undefined : codes.get(is);
    if (code === undefined && /^\d+$/u.test(is)) others.push(is);
    return code === undefined ? [] : [{ ...code, row: top + k, is }];
  });
  const sizes = new Set(lost.map((l) => l.was.length));
  if (others.filter((o) => !sizes.has(o.length)).length * 2 > others.length) return [];
  return kindsOf(lost) >= SEVERAL || lost.some((l) => l.was.length >= LONG) ? lost : [];
}

/** A day with its month and its day in each other's place; null where that is none, or the same. */
function turned(day: string): string | null {
  const [y = "", m = "", d = ""] = day.split("-");
  return Number(d) > 12 || d === m ? null : `${y}-${d}-${m}`;
}

interface Turned extends Lost {
  readonly order: "day" | "month" | null;
}
/** The days of a column whose day and month are in each other's place, where all that can be so are. */
function turnedDays(model: WorkbookModel, { given, cells, top }: Column): Turned[] {
  const days = cells().map((c) => (c === null || c.formula !== null || formatKind(codeOf(model, c)) !== "date" ? null : written(model, c)));
  if (days.every((d) => d === null)) return [];
  const read = given.map((g) => ({ ...g, ...g.days() }));
  const was = new Map<string, Pick<Turned, "was" | "list" | "order">>();
  for (const { each, order, raws, list } of read) {
    if (order === "unknown") return [];
    for (const [k, d] of each.entries()) if (d !== null) was.set(d, { was: raws()[k] ?? "", list, order });
  }
  const isRight = (d: string): boolean => was.has(d) && !was.has(turned(d) ?? d);
  const lost = days.flatMap((is, k): Turned[] => {
    const from = is === null || was.has(is) ? undefined : was.get(turned(is) ?? "");
    return is === null || from === undefined ? [] : [{ ...from, row: top + k, is }];
  });
  const others = new Set(days.filter((d) => d !== null && !was.has(d) && !was.has(turned(d) ?? ""))).size;
  // Days of one weekday are those of a course or a meeting: they stood wrong before.
  if (new Set(days.flatMap((d) => (d === null ? [] : [new Date(d).getUTCDay()]))).size === 1) return [];
  return kindsOf(lost) >= SEVERAL && others * 10 <= kindsOf(lost) && !days.some((d) => d !== null && isRight(d)) ? lost : [];
}

/** The words that pandas reads as no value, and those of them that a person writes as an answer. */
const NO_VALUE: ReadonlySet<string> = new Set(["", "#N/A", "#N/A N/A", "#NA", "-NaN", "-nan", "<NA>", "N/A", "NA", "NULL", "NaN", "None", "n/a", "nan", "null"]);
const ANSWER = /^(?:None|NA)$/u;

/** The answers of a column that are empty cells, where every word that pandas takes for no value is one, and nothing else. A total may stand below. */
function emptied(model: WorkbookModel, { given, cells, top }: Column): Lost[] {
  const isEmpty = cells().map((c) => c === null || (c.formula === null && written(model, c) === ""));
  const isFrom = ({ raws }: GivenColumn, empty: (raw: string) => boolean): boolean => raws().length > 0 && raws().length <= isEmpty.length && raws().every((r, k) => empty(r) === isEmpty[k]);
  if (given.some((g) => isFrom(g, (r) => r === ""))) return [];
  const from = given.find((g) => isFrom(g, (r) => NO_VALUE.has(r)));
  return (from?.raws() ?? []).flatMap((was, k) => (ANSWER.test(was) ? [{ row: top + k, was, is: "", list: from?.list ?? null }] : []));
}

/** "1.234", or "12.500": thousands parted by a point, which a program that is not told so reads as a small number. */
const PARTED = /^-?\d{1,3}(?:\.\d{3})+$/u;
/** The numbers of a column that are a thousandth of what their list writes. */
function thousandths(model: WorkbookModel, { given, cells, top }: Column): Lost[] {
  const all = given.flatMap((g) => g.numbers().map((n, k) => ({ n, was: g.raws()[k] ?? "", list: g.list })));
  const parted = new Map(all.flatMap(({ n, was, list }) => (n !== null && n >= 1000 && PARTED.test(was) ? [[n, { was, list }] as const] : [])));
  if (parted.size === 0) return [];
  const known = new Set([...all.map(({ n }) => n), ...given.filter((g) => g.list === null).flatMap((g) => g.raws().map(Number))]);
  const lost = cells().flatMap((c, k): Lost[] => {
    if (c === null || c.formula !== null || c.input.kind !== "number" || known.has(c.input.n)) return [];
    const from = parted.get(Math.round(c.input.n * 1000));
    return from === undefined || formatKind(codeOf(model, c)) === "date" ? [] : [{ ...from, row: top + k, is: String(c.input.n) }];
  });
  return kindsOf(lost) >= SEVERAL ? lost : [];
}

const TAILED = /^(\d+)\.0$/u;
/** The texts of a column that end in the ".0" which pandas gives a list's whole numbers where the column has a gap. */
function tails(model: WorkbookModel, { given, cells, top }: Column): Lost[] {
  const all = given.flatMap(({ raws, list }) => raws().map((was) => ({ was, list })));
  if (all.some(({ was }) => /^\d*\.\d/u.test(was))) return [];
  const from = new Map(all.flatMap((v) => (/^\d+$/u.test(v.was) ? [[String(Number(v.was)), v] as const] : [])));
  const lost = cells().flatMap((c, k): Lost[] => {
    const is = c?.input.kind === "text" && c.formula === null ? c.input.s.trim() : "";
    const whole = from.get(TAILED.exec(is)?.[1] ?? "");
    return whole === undefined ? [] : [{ ...whole, row: top + k, is: `"${is}"` }];
  });
  return kindsOf(lost) >= SEVERAL ? lost : [];
}

/** One finding for all the columns that lost the same. */
function finding<L extends Lost>(key: string, wrong: readonly Wrong<L>[], say: (first: L, n: number, under: string) => Pick<Finding, "seen" | "fix">): Finding[] {
  const lost = wrong.flatMap((w) => w.lost);
  const [first] = lost;
  if (first === undefined) return [];
  const at = [...Map.groupBy(wrong, (w) => w.column.sheet)].map(([sheet, ws]) => cellsOn(sheet.name, ws.flatMap(({ column, lost: ls }) => ls.map(({ row }) => ({ row, col: column.col })))));
  const under = listed([...new Set(wrong.map((w) => `"${w.column.heading}"`))]);
  return [{ key: `${key} ${wrong.map((w) => `${w.column.sheet.name}/${w.column.heading}`).join("|")}`, at: at.join("; "), ...say(first, lost.length, under), rank: 1 }];
}

/** `"000412" in members.csv is 412 here`, or `"000412" is 412 now` of the workbook as it was. */
const said = ({ was, is, list }: Lost): string => (list === null ? `"${was}" is ${is} now` : `"${was}" in ${list} is ${is} here`);
const FIRST = { day: ["day", 'dayfirst=True, or format="%d/%m/%Y"'], month: ["month", 'format="%m/%d/%Y"'] } as const;

/** Whether a cell of the workbook holds a text of this form. */
const holds = (model: WorkbookModel, form: RegExp): boolean =>
  model.sheets.some((s) => s.cells.rowNumbers().some((r) => s.cells.row(r).some((c) => c.input.kind === "text" && form.test(c.input.s.trim()))));

/** The columns of the workbook whose headings the files share that its values may come from. */
function columnsIn({ was, now }: BookLook, lists: readonly string[]): Column[] {
  if (lists.length === 0 && was === null) return [];
  const given = givenColumns(lists, was?.model ?? null);
  return tableColumns(now.model).flatMap((c): Column[] => {
    const from = given.get(headingKey(c.heading));
    return from === undefined ? [] : [{ ...c, given: from }];
  });
}

/** The cells whose codes lost their zeros: they are to be texts, whatever else a number there would need. */
export const withoutZeros = (look: BookLook): ReadonlySet<CellModel | null | undefined> =>
  new Set(columnsIn(look, givenLists(look.file, look.env)).flatMap((c) => lostZeros(look.now.model, c).map(({ row }) => c.cells()[row - c.top])));

/** The values that came to be others as they were read, by the headings that the files they came from share with this workbook. */
export function lostInReading(look: BookLook): Finding[] {
  const { was, now, file, env } = look;
  const lists = givenLists(file, env);
  const columns = columnsIn(look, lists);
  const wrong = <L extends Lost>(find: (model: WorkbookModel, c: Column) => L[], needs: RegExp | null = null): Wrong<L>[] =>
    lists.length === 0 && was !== null && needs !== null && !holds(was.model, needs) ? [] : columns.flatMap((column) => {
      const lost = find(now.model, column);
      return lost.length === 0 ? [] : [{ column, lost }];
    });
  const empty = wrong(emptied, ANSWER);
  const tailed = wrong(tails);
  // Those that stand for figures are named as such (book-text-figures.ts).
  const figures = new Set<CellModel | null>(tailed.length === 0 ? [] : figuresAsTexts(look).flatMap(({ texts }) => texts.map((t) => t.cell)));
  return [
    ...finding("lost zeros", wrong(lostZeros, CODE), (first, n, under) => ({
      seen: `${n === 1 ? `a value under ${under} lost the zeros it begins` : `${n} values under ${under} lost the zeros they begin`} with: ${said(first)}`,
      fix: "Read what stands under such a heading as text and write it as text (pandas: dtype=str), unless numbers were asked for",
    })),
    ...finding("days turned", wrong(turnedDays), (first, n, under) => ({
      seen: `${n} days under ${under} have their day and their month in each other's place: ${said(first)}`,
      fix: first.order === null ? "Write the days as they were" : `Read them with the ${FIRST[first.order][0]} first (pandas: ${FIRST[first.order][1]})`,
    })),
    ...finding("answers emptied", empty, (first, n, under) => ({
      seen: `${n === 1 ? `an answer under ${under} is an empty cell` : `${n} answers under ${under} are empty cells`}: ${first.list === null ? (n === 1 ? "it said" : "they said") : `${first.list} says`} ${listed([...new Set(empty.flatMap((w) => w.lost.map((l) => `"${l.was}"`)))])}, which pandas reads as no value at all`,
      fix: "Write the words back (pandas keeps them where a file is read with keep_default_na=False), unless empty cells were asked for",
    })),
    ...finding("tails", tailed.filter(({ column }) => !column.cells().some((c) => figures.has(c))), (first, n, under) => ({
      seen: `${n} texts under ${under} end in ".0", which nobody wrote: ${said(first)}`,
      fix: "Write them without it (pandas reads whole numbers so where the column has an empty cell, but not with dtype=str)",
    })),
    ...finding("thousandths", wrong(thousandths), (first, n, under) => ({
      seen: `${n} numbers under ${under} are a thousandth of what they were: ${said(first)}, where the point parts the thousands`,
      fix: 'Read them so (pandas: thousands=".", decimal=",")',
    })),
  ];
}
