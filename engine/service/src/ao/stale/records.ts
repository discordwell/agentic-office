// The records a document keeps of its own versions: a table of versions or changes, with a date to each. Their rows
// say what was so then, so a value a save changes stays in them.
import { datesIn } from "./dates.ts";
import type { Place } from "./places.ts";

const VERSION =
  /(?<!\p{L})(?:version|vers\.?|rev\.?|revision|issue|edition|ausgabe|fassung|versie|versión|versione|versão|utgave|udgave|utgåva|wersja|révision|revisión)(?!\p{L})/iu;
const DATED = /(?<!\p{L})(?:date|dated|datum|fecha|data|dato|when)(?!\p{L})/iu;
const CHANGED =
  /(?:chang|amend|modifi|änder|ændr|endr|ändr|wijzig|cambio|alteraç|zmian|histor|verlauf|updates?(?!\p{L}))/iu;

/** What a label names of the whole document: its date, its version, whom or what it is for. */
const WHOLE =
  /^(?:issued?|stand|as of|(?:last )?(?:updated|revised|reviewed)|client|customer|project|company|title|prepared for|kunde|auftraggeber|projekt|projet|client|cliente|proyecto|projeto|progetto|klant|kund|klient|stand vom|mise à jour)(?!\p{L})/iu;
export const ofWhole = (label: string): boolean =>
  WHOLE.test(label) || /^\P{L}*\p{L}+(?: \p{L}+)?\P{L}*$/u.test(label) && (VERSION.test(label) || DATED.test(label));

export interface RecordTable {
  readonly table: string;
  readonly header: Place;
  readonly rows: readonly Place[];
}

/** Whether the first row's labels are those of a record: two of a version, a date and a change. */
const heads = (cells: readonly string[]): boolean =>
  [VERSION, DATED, CHANGED].filter((is) => cells.some((c) => c.length < 40 && is.test(c))).length >= 2;

/** The tables of the places that record versions: labelled so, and dated in most of their rows. */
export function recordTables(places: readonly Place[]): RecordTable[] {
  const by = new Map<string, Place[]>();
  for (const p of places)
    if (p.cells !== undefined && p.table !== undefined) by.set(p.table, [...(by.get(p.table) ?? []), p]);
  return [...by].flatMap(([table, [header, ...rows]]): RecordTable[] => {
    const filled = rows.filter((r) => (r.cells ?? []).some((c) => c.trim() !== ""));
    const dated = filled.filter((r) => (r.cells ?? []).some((c) => datesIn(c).length > 0));
    return header !== undefined && heads(header.cells ?? []) && filled.length > 0 && dated.length * 2 > filled.length
      ? [{ table, header, rows: filled }]
      : [];
  });
}
