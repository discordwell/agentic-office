// Which words of a workbook somebody may have taken out so that whoever gets it does not read them: a person's name, by
// the heading of its column or the label beside it, an e-mail address, and all that a sheet held which went as a whole.
// Not a product that left a price list, a project, a place or a heading: of those nobody minds that a store keeps them.
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { sheetsNow, textOf } from "./book-things.ts";

/** A heading over people or those one deals with. */
const PEOPLE = /(?<!\p{L})(?:employee|staff member|colleague|client|customer|owner|tenant|resident|contact|member|patient|pupil|student|teacher|volunteer|guest|attendee|participant|applicant|candidate|manager|assignee|assigned to|responsible|signed by|prepared by|payee|donor|driver|person|full name|kunde|kundin|mitarbeiter(?:in)?|ansprechpartner(?:in)?|mieter(?:in)?|cliente|empleado|contacto|employé|salarié|locataire)s?(?!\p{L})/iu;
/** What makes such a heading one of something else: "Customer type", "Member price". */
const OF_THEM = /(?<!\p{L})(?:id|no|number|count|type|status|segment|group|rating|category|price|cost|date|notes?|method|reason|source|region|site|since|role)(?!\p{L})/iu;
const NAME = /^(?:name|names|nom|nombre)$/iu;
/** A heading beside "Name" that only people have; places, goods and projects have names too. */
const OF_PEOPLE = /(?<!\p{L})(?:team|role|job|position|salary|wages?|pay|hours|days|shifts?|phone|telephone|mobile|e-?mail|born|birth|age|joined|leave|absences?|grade|class)(?!\p{L})/iu;
const OF_GOODS = /(?<!\p{L})(?:price|cost|qty|quantity|stock|unit|units|sku|product|item|size|colour|color|weight|supplier)(?!\p{L})/iu;
/** Two words to five, each with a capital: "Maud Quillfern", "Sandoe & Trask Ltd". */
const CALLED = /^\p{Lu}[\p{L}\p{M}'’.-]*(?:\s+(?:(?:of|the|and|de|van|von|der|&)\s+)*\p{Lu}[\p{L}\p{M}'’.-]*){1,4}$/u;
/** Who is no person though the words have capitals. */
const NOBODY = /(?<!\p{L})(?:team|office|department|dept|board|committee|vacant|various|unknown|none|total|totals)(?!\p{L})/iu;
const MAIL = /^[^\s@]+@[^\s@]+\.\p{L}+$/u;

type TextAt = (row: number, col: number) => string;

const isPeople = (heading: string): boolean => heading.split(/\s+/u).length <= 4 && PEOPLE.test(heading) && !OF_THEM.test(heading);

/** Whether the row's headings tell that "Name" in it is people's. */
function namesPeople(at: TextAt, row: number, cols: readonly number[]): boolean {
  const heads = cols.map((c) => at(row, c));
  return heads.some((h) => OF_PEOPLE.test(h)) && !heads.some((h) => OF_GOODS.test(h));
}

/** Whether a heading over the cell, with no gap between, or the label left of it says that a person stands there. */
function overPeople(at: TextAt, row: number, col: number, colsOf: (row: number) => readonly number[]): boolean {
  if (isPeople(at(row, col - 1).replace(/:$/u, ""))) return true;
  for (let r = row - 1; at(r, col) !== ""; r--) if (isPeople(at(r, col)) || (NAME.test(at(r, col)) && namesPeople(at, r, colsOf(r)))) return true;
  return false;
}

function peopleOn(s: SheetModel): string[] {
  const rows = new Map(s.cells.rowNumbers().map((r) => [r, new Map(s.cells.row(r).map((c) => [c.at.col, textOf(c).trim()] as const))] as const));
  const at: TextAt = (r, c) => rows.get(r)?.get(c) ?? "";
  const colsOf = (r: number): number[] => [...(rows.get(r)?.keys() ?? [])];
  return [...rows].flatMap(([r, cells]) =>
    [...cells].flatMap(([c, text]) => (MAIL.test(text) || (CALLED.test(text) && !NOBODY.test(text) && overPeople(at, r, c, colsOf)) ? [text] : [])),
  );
}

const allOn = (s: SheetModel): string[] => s.cells.rowNumbers().flatMap((r) => s.cells.row(r).map((c) => textOf(c).trim()));

/** The words of the old workbook that somebody may mind: people's, and those of a sheet that the new one has not. */
export function privateWords(was: WorkbookModel, now: WorkbookModel): { readonly people: ReadonlySet<string>; readonly sheets: ReadonlySet<string> } {
  const stays = sheetsNow(was, now);
  const [stay, gone] = [was.sheets.filter((s) => stays.has(s)), was.sheets.filter((s) => !stays.has(s))];
  return { people: new Set(stay.flatMap(peopleOn)), sheets: new Set(gone.flatMap(allOn)) };
}
