// The records a document keeps of its own versions: a table of versions or changes with a date to each, or a run of
// lines that each open with a version and its day. Their rows say what was so then, so a value a save changes stays in
// them; the newest says how far the record goes.
import { datesIn, type DateIn, type Day } from "./dates.ts";
import { partsOf, type Part } from "./parts.ts";
import type { Place } from "./places.ts";
import { CHANGED, DATED, NAMES, NUMBER, VERSION, versionIn } from "./version.ts";

export interface VersionRecord {
  /** The places of the record, its labels' row included, by id. */
  readonly ids: ReadonlySet<string>;
  readonly rows: readonly Place[];
  readonly newest: { readonly place: Place; readonly version: string | null; readonly day: DateIn | null };
  /** Whether the newest stands first. */
  readonly down: boolean;
  /** Whether its labels say that a row tells what changed: a table of approvals gives versions and days alone. */
  readonly told: boolean;
  /** The part of the file whose versions it keeps, as a quoted document's; null for the file's own. */
  readonly part: Part | null;
}

/** The day a row or an entry gives itself: of a table that keeps the days in a column, that column's, as a row's words can name others. */
const dayOf = (p: Place, column: number): DateIn | null => datesIn(column === -1 ? p.text : (p.cells?.[column] ?? ""))[0] ?? null;
const order = (d: Day | undefined): number => (d === undefined ? 0 : (d.y ?? 0) * 400 + d.m * 32 + (d.d ?? 0));

/** The version a row or an entry gives itself. */
function versionOf(p: Place, column: number): string | null {
  const cell = p.cells === undefined ? p.text : (p.cells[column] ?? "");
  return new RegExp(`^\\s*(?:(?:${NAMES}|rev|ver) ?)?v?(?<n>${NUMBER})`, "iu").exec(cell)?.groups?.["n"] ?? null;
}

type Found = Omit<VersionRecord, "part">;

/** `version` and `date`: the columns of a table that hold them, -1 for none. */
function recordOf(ids: readonly Place[], rows: readonly Place[], { version, date }: { readonly version: number; readonly date: number }, told: boolean): Found | null {
  const [first, last] = [rows[0], rows.at(-1)];
  if (first === undefined || last === undefined) return null;
  // A row whose day is still to be filled in is as new as the end it stands at.
  const days = rows.flatMap((r) => dayOf(r, date)?.days[0] ?? []);
  const down = order(days[0]) > order(days.at(-1));
  const place = down ? first : last;
  return {
    ids: new Set(ids.map((p) => p.id)),
    rows,
    newest: { place, version: versionOf(place, version), day: dayOf(place, date) },
    down,
    told,
  };
}

/** Labels of a list of things to do or of a stock, whose rows are no versions. */
const TRACKED =
  /(?<!\p{L})(?:status|due|priority|assigned|assignee|severity|resolved|closed|balance|amount|quantity|qty|price|cost|fällig|priorität|betrag|menge|preis|saldo|échéance|montant|quantité|prix|estado|importe|cantidad|precio)(?!\p{L})/iu;
const VERSIONS = new RegExp(`^\\s*(?:(?:${NAMES}|rev|ver) ?)?v?${NUMBER}`, "iu");

/** Whether a table's labels can be those of a record of versions: two of a version, a date and a change. */
export const recordLabels = (labels: readonly string[]): boolean =>
  [VERSION, DATED, CHANGED].filter((is) => labels.some((c) => c.length < 40 && is.test(c))).length > 1 &&
  !labels.some((c) => TRACKED.test(c));

/** Whether a table is a record of versions: its labels say so, and most rows have a day and a version or a change in words. */
export function isRecord(labels: readonly string[], rows: readonly (readonly string[])[]): boolean {
  if (!recordLabels(labels)) return false;
  const [version, change] = [VERSION, CHANGED].map((is) => labels.findIndex((c) => c.length < 40 && is.test(c)));
  const filled = rows.filter((r) => r.some((c) => c.trim() !== ""));
  const most = (is: (r: readonly string[]) => boolean): boolean => filled.filter(is).length * 2 > filled.length;
  const told = (r: readonly string[]): boolean =>
    version === undefined || version === -1
      ? ((r[change ?? -1] ?? "").match(/\p{L}{2,}/gu) ?? []).length > 1
      : VERSIONS.test(r[version] ?? "");
  return most((r) => datesIn(r.join(" | ")).length > 0) && most(told);
}

function tableRecords(places: readonly Place[]): Found[] {
  const rowsIn = places.filter((p) => p.cells !== undefined && p.table !== undefined);
  return [...Map.groupBy(rowsIn, (p) => p.table).values()].flatMap(([header, ...rows]): Found[] => {
    const cells = header?.cells ?? [];
    const filled = rows.filter((r) => (r.cells ?? []).some((c) => c.trim() !== ""));
    if (header === undefined || !isRecord(cells, filled.map((r) => r.cells ?? []))) return [];
    const dated = cells.findIndex((c) => c.length < 40 && DATED.test(c));
    // A label can speak of a day over a column that holds none.
    const date = filled.some((r) => dayOf(r, dated) !== null) ? dated : -1;
    const r = recordOf([header, ...rows], filled, { version: cells.findIndex((c) => VERSION.test(c)), date }, cells.some((c) => CHANGED.test(c)));
    return r === null ? [] : [r];
  });
}

/** Opens with a version and then its day: "3.1, 2 March 2027: new cold store", "Version 2 (May 2026)", not "5 April 2027". */
const ENTRY = new RegExp(`^(?:(?:${NAMES}|rev|ver) ?)?v?${NUMBER}[ ,:(–—-]`, "iu");
function isEntry(p: Place): boolean {
  const version = p.kind === "line" || p.kind === "head" ? ENTRY.exec(p.text) : null;
  const day = version === null ? undefined : datesIn(p.text)[0];
  return version !== null && day !== undefined && day.at >= version[0].length && day.at < 24;
}

/** Lines between two entries of one list, what an entry says of its version among them. */
const BETWEEN = 12;

/** The runs of lines that each open with another version and its day; a heading of its own ends one. */
function listRecords(places: readonly Place[]): Found[] {
  const runs: Place[][] = [[]];
  let since = 0;
  for (const p of places) {
    const entry = isEntry(p);
    since = entry ? 0 : since + 1;
    if ((!entry && p.level !== undefined) || since > BETWEEN) runs.push([]);
    if (entry) runs.at(-1)?.push(p);
  }
  return runs.flatMap((run) => {
    const versions = new Set(run.map((p) => versionOf(p, 0)));
    const r = run.length < 2 || versions.size < run.length ? null : recordOf(run, run, { version: 0, date: -1 }, true);
    return r === null ? [] : [r];
  });
}

/** The records of versions the places hold, each with the part of the file it is of. */
export function versionRecords(places: readonly Place[]): VersionRecord[] {
  const found = [...tableRecords(places), ...listRecords(places)];
  if (found.length === 0) return [];
  const partOf = partsOf(places);
  return found.map((r) => {
    const part = r.rows[0] === undefined ? null : partOf(r.rows[0]);
    if (part === null || part.appendix) return { ...r, part };
    // The one record of a file is the file's, wherever it stands, unless a version beside it is of something quoted.
    const quoted = places.some((p) => part.ids.has(p.id) && !r.ids.has(p.id) && versionIn(p) !== null);
    return { ...r, part: part.first || (found.length === 1 && !quoted) ? null : part };
  });
}

/** Which quoted document a place belongs to, by its part of the file; null for the file's own words. */
export function quotedIn(places: readonly Place[], records: readonly VersionRecord[]): (p: Place) => Part | null {
  const partOf = partsOf(places);
  const kept = records.flatMap((r) => (r.part === null ? [] : [r.part]));
  return (p) => {
    const part = partOf(p);
    return kept.find((x) => x.ids.has(p.id)) ?? (part?.appendix === true ? part : null);
  };
}
