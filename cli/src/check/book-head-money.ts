// Amounts that show another currency than their heading says: "$997" under "Total (£)", as when a script takes a format
// from an example. Certain, since the sign is the file's own on both sides; a format that Excel shows in the reader's own
// currency (one of its built-in ones) is passed over.
import { sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import type { CellModel, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { shownText } from "@agentic-office/service/core/regions";
import { oldOf } from "./book-columns.ts";
import { cellsOn } from "./book-places.ts";
import { headed, type Under } from "./book-raw-shares.ts";
import type { BookLook } from "./parts.ts";

const SIGNS: readonly (readonly [sign: string, said: RegExp])[] = [
  ["£", /£|(?<!\p{L})GBP(?!\p{L})/u],
  ["€", /€|(?<!\p{L})EUR(?!\p{L})/u],
  ["$", /\$|(?<!\p{L})USD(?!\p{L})/u],
];
/** The same in the words of a row, "Total in US dollars". */
const IN_WORDS: Readonly<Record<string, RegExp>> = { "£": /(?<!\p{L})(?:pounds?|sterling)(?!\p{L})/iu, "€": /(?<!\p{L})euros?(?!\p{L})/iu, $: /(?<!\p{L})dollars?(?!\p{L})/iu };
const signsIn = (text: string): string[] => SIGNS.flatMap(([sign, said]) => (said.test(text) ? [sign] : []));
/** A file's own formats have numbers from here on (ISO/IEC 29500-1 18.8.30); those below follow the reader's country. */
const OWN = 164;
/** The one currency that a cell's format writes: "[$€-407]" has a sign, "[$-409]" a language alone. */
function signOf(model: WorkbookModel, c: CellModel): string | null {
  const form = model.styles.xf(c.xf);
  if (form === undefined || form.numFmtId < OWN) return null;
  const [sign, ...more] = signsIn((form.code.split(";")[0] ?? "").replace(/\[\$([^\]-]*)[^\]]*\]/gu, "$1"));
  return more.length > 0 ? null : (sign ?? null);
}

interface Off extends Under {
  readonly says: string;
  readonly shows: string;
}
function offOn(model: WorkbookModel, sheet: SheetModel): Off[] {
  const isNumber = (c: CellModel): boolean => (c.formula === null ? c.input.kind === "number" : c.cached === null || c.cached.kind === "number");
  const isOwn = ({ at }: CellModel, sign: string): boolean =>
    sheet.cells.row(at.row).some(({ at: { col }, input }) => col < at.col && input.kind === "text" && (signsIn(input.s).includes(sign) || IN_WORDS[sign]?.test(input.s) === true));
  return headed(sheet, isNumber).flatMap((u): Off[] => {
    const [says, ...more] = signsIn(u.heading);
    const shows = says === undefined || more.length > 0 ? null : signOf(model, u.cell);
    return says === undefined || shows === null || shows === says || isOwn(u.cell, shows) ? [] : [{ ...u, says, shows }];
  });
}

export function headMoney({ was, now }: BookLook): Finding[] {
  const olds = new Map(was === null ? [] : [...sheetsNow(was.model, now.model)].map(([old, sheet]) => [sheet, old] as const));
  return now.model.sheets.flatMap((sheet): Finding[] => {
    const [all, old] = [offOn(now.model, sheet), olds.get(sheet)];
    if (all.length === 0) return [];
    const had = new Set(old === undefined || was === null ? [] : offOn(was.model, old).map((u) => u.cell));
    const before = old === undefined ? null : oldOf(old, sheet);
    const isNew = (u: Off): boolean => { const then = before?.(u.cell); return then === undefined || !had.has(then); };
    return [...Map.groupBy(all, (u) => `${u.cell.at.col} ${u.heading}`).values()].flatMap((column): Finding[] => {
      const [first] = column;
      if (first === undefined || !column.every(isNew)) return [];
      const example = column.map((u) => shownText(u.cell, now.model).shown).find((t) => t !== "") ?? first.shows;
      const others = all.filter((u) => !isNew(u) && u.shows === first.shows && u.says === first.says);
      return [
        {
          ...{ key: `head money ${sheet.name} ${first.cell.at.col}`, at: cellsOn(sheet.name, column.map((u) => u.cell.at)), rank: 2 },
          seen: `under "${first.heading}" ${column.length === 1 ? "it shows" : "they show"} ${first.shows}, as in "${example}"${others.length === 0 ? "" : `, and so ${others.length === 1 ? "does" : "do"} ${cellsOn(sheet.name, others.map((u) => u.cell.at)).replace(/^sheet ".*", /u, "")}, which the file had before`}`,
          fix: `Put the heading's ${first.says} in the number format${others.length === 0 ? "" : ", and say in your reply that the file's own cells show the other sign"}`,
        },
      ];
    });
  });
}
