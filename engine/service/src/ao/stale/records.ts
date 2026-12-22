// The records a document keeps of its own versions: a table of versions or changes with a date to each, or a run of
// lines that each open with a version and its day. Their rows say what was so then, so a value a save changes stays in
// them; the newest says how far the record goes. And the version the document gives itself, in its title, its header or
// a labelled line.
import { datesIn, type DateIn, type Day } from "./dates.ts";
import { labelOf, type Place } from "./places.ts";

const NAMES =
  "version|vers\\.|rev\\.|revision|issue|edition|ausgabe|fassung|versie|versión|versione|versão|utgave|udgave|utgåva|wersja|révision|revisión|revisione|revisão|revisie|revisjon";
const VERSION = new RegExp(`(?<!\\p{L})(?:${NAMES}|rev|ver)(?!\\p{L})`, "iu");
const DATED = /(?<!\p{L})(?:date|dated|datum|fecha|data|dato|when)(?!\p{L})/iu;
const CHANGED =
  /(?:chang|amend|modifi|änder|ændr|endr|ändr|wijzig|cambio|alteraç|zmian|histor|verlauf|updates?(?!\p{L}))/iu;

/** What a label names of the whole document: its date, its version, whom or what it is for. */
const WHOLE =
  /^(?:issued?|stand|as of|(?:last )?(?:updated|revised|reviewed)|client|customer|project|company|title|prepared for|kunde|auftraggeber|projekt|projet|cliente|proyecto|projeto|progetto|klant|kund|klient|mise à jour)(?!\p{L})/iu;
export const ofWhole = (label: string): boolean =>
  WHOLE.test(label) ||
  (/^\P{L}*\p{L}+(?: \p{L}+)?\P{L}*$/u.test(label) && (VERSION.test(label) || DATED.test(label)));

/** The version a document gives itself: its number or letter as written, less a "v". */
export interface VersionIn {
  readonly k: "version";
  readonly text: string;
  readonly at: number;
}

const NUMBER = "(?:\\d+(?:\\.\\d+)*[a-z]?|\\p{Lu})(?![\\p{L}\\p{N}]|[.,]\\p{N})";
const NAMED = new RegExp(
  `(?<![\\p{L}\\p{N}])(?:(?:${NAMES}|rev|ver)(?: (?:no|nr|number|nummer)\\.?)?:? ?v?|v\\.? ?(?=\\d+\\.\\d))(?<n>${NUMBER})`,
  "giu",
);
const LABEL = new RegExp(`^(?:document |current |this )?(?:${NAMES}|rev|ver)(?: (?:no\\.?|nr\\.?|number))?$`, "iu");

/** The version a place gives as the document's own: in a title, a header or a property, under its label, or as a line's first words. */
export function versionIn(p: Place): VersionIn | null {
  const label = labelOf(p);
  if (label !== null && LABEL.test(label.trim())) {
    const at = p.label === undefined ? p.text.indexOf(label) + label.length : 0;
    const m = new RegExp(`^[\\s|:]*v?(?<n>${NUMBER})`, "du").exec(p.text.slice(at));
    const span = m?.indices?.groups?.["n"];
    return m === null || span === undefined ? null : { k: "version", text: m.groups?.["n"] ?? "", at: at + span[0] };
  }
  const wide = p.kind === "running" || p.kind === "head" || p.kind === "unseen";
  for (const m of p.text.matchAll(NAMED)) {
    const n = m.groups?.["n"] ?? "";
    // "Issue of" and "version a" name none.
    if (n !== n.toUpperCase() && !/\d/u.test(n)) continue;
    return wide || (p.kind === "line" && m.index < 3) ? { k: "version", text: n, at: m.index + m[0].length - n.length } : null;
  }
  return null;
}

export interface VersionRecord {
  /** The places of the record, its labels' row included, by id. */
  readonly ids: ReadonlySet<string>;
  readonly rows: readonly Place[];
  readonly newest: { readonly place: Place; readonly version: string | null; readonly day: DateIn | null };
  /** Whether the newest stands first. */
  readonly down: boolean;
}

const dayOf = (p: Place): DateIn | null => datesIn(p.text)[0] ?? null;
const order = (d: Day | undefined): number => (d === undefined ? 0 : (d.y ?? 0) * 400 + d.m * 32 + (d.d ?? 0));

/** The version a row or an entry gives itself. */
function versionOf(p: Place, column: number): string | null {
  const cell = p.cells === undefined ? p.text : (p.cells[column] ?? "");
  return new RegExp(`^\\s*(?:(?:${NAMES}|rev|ver) ?)?v?(?<n>${NUMBER})`, "iu").exec(cell)?.groups?.["n"] ?? null;
}

function recordOf(ids: readonly Place[], rows: readonly Place[], column: number): VersionRecord | null {
  const [first, last] = [rows[0], rows.at(-1)];
  if (first === undefined || last === undefined) return null;
  const down = order(dayOf(first)?.days[0]) > order(dayOf(last)?.days[0]);
  const place = down ? first : last;
  return {
    ids: new Set(ids.map((p) => p.id)),
    rows,
    newest: { place, version: versionOf(place, column), day: dayOf(place) },
    down,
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

function tableRecords(places: readonly Place[]): VersionRecord[] {
  const rowsIn = places.filter((p) => p.cells !== undefined && p.table !== undefined);
  return [...Map.groupBy(rowsIn, (p) => p.table).values()].flatMap(([header, ...rows]): VersionRecord[] => {
    const cells = header?.cells ?? [];
    const filled = rows.filter((r) => (r.cells ?? []).some((c) => c.trim() !== ""));
    if (header === undefined || !isRecord(cells, filled.map((r) => r.cells ?? []))) return [];
    const r = recordOf([header, ...rows], filled, cells.findIndex((c) => VERSION.test(c)));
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

function listRecords(places: readonly Place[]): VersionRecord[] {
  const entries = places.filter(isEntry);
  const versions = new Set(entries.map((p) => versionOf(p, 0)));
  const r = entries.length < 2 || versions.size < entries.length ? null : recordOf(entries, entries, 0);
  return r === null ? [] : [r];
}

/** The records of versions the places hold. */
export const versionRecords = (places: readonly Place[]): VersionRecord[] => [
  ...tableRecords(places),
  ...listRecords(places),
];
