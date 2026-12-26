// A sheet that a script made as the copy of another, with less than that one has: openpyxl's copy_worksheet carries the
// cells and their looks and leaves behind the panes that stay in view, the colour rules, the drop-down lists and the rows
// that print on each page. The copy looks right at a glance, and no month in it turns red any more. What the sheet it was
// made of showed wrong already, a wide page or a text cut off, is no fault of the copy's.
import { sheetsNow, type BookRead, type Finding } from "@agentic-office/service/ao/check";
import { isFilled } from "@agentic-office/service/core/regions";
import type { CellModel, SheetModel } from "@agentic-office/service/core/sml";
import { columnLetters, formatA1, type Area } from "@agentic-office/types";
import { listed } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

/** Texts that both hold in the same cells from which on one is the other's copy, and the share of the first's that they are. */
const TEXTS = 8;
const ALIKE = 0.9;
/** Cells from which on a sheet that holds what the other does in every one of them, and no more, is its copy. */
const EVERY = 4;
/** Ranges named of a rule. */
const NAMED = 2;

const filled = (s: SheetModel): CellModel[] => s.cells.rowNumbers().flatMap((r) => s.cells.row(r).filter(isFilled));

const isSame = (sheet: SheetModel, c: CellModel): boolean => {
  const copy = sheet.cells.get(c.at.row, c.at.col);
  return JSON.stringify(copy?.input) === JSON.stringify(c.input) && copy?.formula?.stored === c.formula?.stored;
};

/** Whether nearly all of a sheet's cells stand in the other where they stand in it, their texts the same, and little more. */
function isCopy(sheet: SheetModel, own: readonly CellModel[], of: readonly CellModel[]): boolean {
  if (own.length > of.length / ALIKE) return false;
  const there = of.map((c) => ({ c, copy: sheet.cells.get(c.at.row, c.at.col) }));
  const texts = there.filter(({ c }) => c.formula === null && c.input.kind === "text");
  const same = texts.filter(({ c }) => isSame(sheet, c)).length;
  if (own.length === of.length && of.length >= EVERY && of.every((c) => isSame(sheet, c))) return true;
  return same >= TEXTS && same >= ALIKE * texts.length && there.filter(({ copy }) => copy !== undefined && isFilled(copy)).length >= ALIKE * of.length;
}

const areas = (at: readonly Area[]): string => `${at.slice(0, NAMED).map((a) => formatA1(a, null)).join(", ")}${at.length > NAMED ? ` and ${at.length - NAMED} more` : ""}`;

/** What the copy has none of, each with the call that sets it. */
function lacks(sheet: SheetModel, of: SheetModel): { readonly what: string; readonly set: string }[] {
  const [rules, lists] = [of.conditional.flatMap((c) => c.at), of.validations.flatMap((v) => v.at)];
  const { frozen } = of;
  const pane = frozen === null ? "" : `${columnLetters(frozen.cols + 1)}${frozen.rows + 1}`;
  const titles = of.print.titleRows;
  return [
    ...(rules.length > 0 && sheet.conditional.length === 0 ? [{ what: `the colour rule${rules.length === 1 ? "" : "s"} on ${areas(rules)}`, set: "conditional_formatting.add" }] : []),
    ...(lists.length > 0 && sheet.validations.length === 0 ? [{ what: `the drop-down lists and input rules on ${areas(lists)}`, set: "add_data_validation" }] : []),
    ...(frozen !== null && sheet.frozen === null ? [{ what: `the panes that stay in view (${pane})`, set: `freeze_panes = "${pane}"` }] : []),
    ...(titles !== null && sheet.print.titleRows === null ? [{ what: "the rows that print on each page", set: `print_title_rows = "${titles.first}:${titles.last}"` }] : []),
  ];
}

interface Copied {
  readonly sheet: SheetModel;
  /** The sheet it was made of, as it is now, and as it was. */
  readonly of: SheetModel;
  readonly was: SheetModel;
}

/** The new sheets that are copies of old ones. */
function copiesIn(was: BookRead | null, now: BookRead): Copied[] {
  if (was === null) return [];
  const kept = [...sheetsNow(was.model, now.model)];
  const put = now.model.sheets.filter((s) => s.kind === "worksheet" && !kept.some(([, to]) => to === s));
  if (put.length === 0) return [];
  // A copy may have been made before the sheet itself was changed, or after.
  const from = kept.map(([old, of]) => ({ old, of, states: [filled(of), filled(old)] }));
  return put.flatMap((sheet) => {
    const own = filled(sheet);
    // Of twelve months of one form the copy is of the one it has the most from, figures and all.
    const alike = from.flatMap((k) => k.states.flatMap((cells) => (isCopy(sheet, own, cells) ? [{ k, same: cells.filter((c) => isSame(sheet, c)).length }] : [])));
    const source = alike.toReversed().toSorted((a, b) => b.same - a.same)[0]?.k;
    return source === undefined ? [] : [{ sheet, of: source.of, was: source.old }];
  });
}

const COPIED = "copied sheet";
/** What is a fault of a copy though the sheet it was made of has it not: said of the workbook as it is. */
const OF_COPIES = new RegExp(`^(?:${COPIED}|unmarked sheets|names another sheet|reads the sheet before) `, "u");
const isOn = (f: Finding, name: string): boolean => f.at.includes(`"${name}"`) || f.at.includes(`${name}!`) || f.at.includes(`'${name.replaceAll("'", "''")}'!`);

/** What kind of fault a finding tells of; its key goes on with the cells, which are fewer once the source's are off it. */
const kindOf = (f: Finding): string => f.key.split(" ", 1).join("");

/**
 * What `find` says of the workbook, less what the sheets that were made as copies had from those they were made of:
 * found again with each of these in the old workbook too, under the copy's name.
 */
export async function sinceCopied(was: BookRead | null, now: BookRead, find: (was: BookRead | null) => Promise<Finding[]>): Promise<Finding[]> {
  const found = await find(was);
  const copies = was === null ? [] : copiesIn(was, now);
  const onCopy = (f: Finding): boolean => !OF_COPIES.test(f.key) && copies.some((c) => isOn(f, c.sheet.name));
  if (was === null || !found.some(onCopy)) return found;
  const sheets = [...was.model.sheets, ...copies.map((c): SheetModel => ({ ...c.was, name: c.sheet.name, key: c.sheet.key }))];
  const again = await find({ ...was, model: { ...was.model, sheets } });
  const kinds = new Set(found.filter(onCopy).map(kindOf));
  return [...found.filter((f) => OF_COPIES.test(f.key)), ...again.filter((f) => !OF_COPIES.test(f.key) && (!onCopy(f) || kinds.has(kindOf(f))))];
}

export function copiedSheets({ was, now }: BookLook): Finding[] {
  const short = copiesIn(was, now).flatMap(({ sheet, of }) => {
    const less = lacks(sheet, of);
    return less.length === 0 ? [] : [{ sheet, of: of.name, less }];
  });
  return [...Map.groupBy(short, (s) => JSON.stringify([s.of, s.less])).values()].flatMap((all): Finding[] => {
    const [first] = all;
    if (first === undefined) return [];
    const one = all.length === 1;
    return [
      {
        key: `${COPIED} ${all.map((s) => s.sheet.name).join("|")}`,
        at: `${one ? "sheet" : "sheets"} ${listed(all.map((s) => `"${s.sheet.name}"`))}`,
        seen: `made as ${one ? "a copy" : "copies"} of "${first.of}", and what that one has is missing there: ${listed(first.less.map((l) => l.what))}`,
        fix: `Set ${first.less.length === 1 ? "that" : "those"} on ${one ? "the copy" : "each copy"} too (openpyxl: ${listed(first.less.map((l) => l.set))}), as copy_worksheet leaves them behind`,
        rank: 2,
      },
    ];
  });
}
