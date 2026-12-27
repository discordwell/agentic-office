// Words a piece of work typed to hold the place of others and left: "[date]", "Dear [Name]", "TBC", filler Latin. A
// file that held such words before keeps to its way of showing what is open, and one with many is a form or a draft for
// a person to fill in, so neither is named; nor is a bracket round anything else, as [sic], [3] and [the Tenant] are.
import type { Place } from "./places.ts";

export interface StandIn {
  readonly place: Place;
  readonly at: number;
  readonly text: string;
  /** Of a sheet's row, the cell it is in. */
  readonly column: number | null;
}

/** Past this many places the words are a form's. */
export const MOST_LEFT = 5;

/** What a bracket asks for, as its last word or its first before "of": "[start date]", "[name of the tenant]". */
const ASKED: ReadonlySet<string> = new Set(
  "name date address town city postcode street amount phone number signature email e-mail company navn dato adresse beløp telefon nummer sted underskrift datum betrag anschrift ort unterschrift nom montant lieu fecha nombre importe lugar naam adres bedrag namn belopp nome importo luogo".split(
    " ",
  ),
);
/** The same at the end of one word, as "[Rechnungsnummer]" and "[kundenavn]". */
const COMPOUND = /(?:navn|dato|adresse|nummer|datum|beløp|betrag|anschrift|namn|belopp|naam)$/u;
const OF: ReadonlySet<string> = new Set(["of", "for", "til", "på", "der", "des", "van", "de", "du"]);
/** "[insert the rent]", "[your address]". */
const TOLD: ReadonlySet<string> = new Set(["insert", "enter", "your", "tbc", "tbd", "tba"]);
const WORDS = 5;
/** A line of an address block, which holds a digit as no other gap does. */
const LINE = /^address line \d$/iu;

function asks(inside: string): boolean {
  const words = inside.trim().toLowerCase().split(/\s+/u);
  const [first = "", second = ""] = words;
  const last = words.at(-1) ?? "";
  if (LINE.test(inside.trim())) return true;
  if (words.length > WORDS || /\d/u.test(inside)) return false;
  return (
    TOLD.has(first) || /^x{2,}$/u.test(inside) || ASKED.has(last) || COMPOUND.test(last) || (ASKED.has(first) && OF.has(second))
  );
}

const BRACKET = /(?<![\p{L}\p{N}\]/])\[([^[\]\n]{2,40})\](?!\()/gu;
/** What a bracket says is still to be written there: "[Phone numbers to be added before printing.]". A day to be confirmed is not known yet, which an honest file says. */
const OWED =
  /(?<![\p{L}\p{N}\]/])\[(?:[^[\]\n]{0,80}\s)?(?:to be (?:added|inserted|filled in|supplied|provided|completed|found|sourced)|à (?:compléter|insérer|ajouter)|einzufügen|zu ergänzen|(?:fylles|settes) inn|por completar|da (?:completare|inserire)|in te vullen)(?:[\s,.][^[\]\n]{0,60})?\](?!\()/giu;
/** Alone, or as a figure or a day still open: "XX kr", "NOK XXX", "XX.XX.2027". */
const BARE =
  /\b(?:TBC|TBD|TBA)\b|\b[Ll]orem ipsum\b|\bXX(?:[./-]X{2,4})+\b|\bXX[./-]XX(?=[./-]\d)|\bX{2,}(?=\s?(?:kr|kroner|NOK|SEK|DKK|EUR|USD|GBP|[€$£%])(?!\p{L}))|(?<=(?:\b(?:kr|NOK|SEK|DKK|EUR|USD|GBP)|[€$£])\s?)X{2,}\b/gu;

/** What it asks for, and then where that is, or why it is not there: "[postal address from the register]", "[phone number: not in the file]". */
const NOTED = /(?<![\p{L}\p{N}\]/])\[([^[\]\n:]{2,40}?)(?::|\s(?:from|as|per)|,? (?:not|to) (?:in|given|add))\s[^[\]\n]{2,80}\](?!\()/giu;
const isNoted = (head: string): boolean => ASKED.has(head.trim().toLowerCase().split(/\s+/u).at(-1) ?? "") && asks(head);
/** What a gap asks for, without its brackets and what is noted behind. */
export const askedIn = (gap: string): string => [...gap.matchAll(NOTED)].map((m) => m[1] ?? "").find(isNoted)?.trim() ?? gap.replace(/^\[|\]$/gu, "").trim();

const found = (text: string): RegExpExecArray[] => [
  ...[...text.matchAll(BRACKET)].filter((m) => asks(m[1] ?? "")),
  ...[...text.matchAll(NOTED)].filter((m) => !asks(m[0].slice(1, -1)) && isNoted(m[1] ?? "") && m[0].match(OWED) === null),
  ...[...text.matchAll(OWED)].filter((m) => !asks(m[0].slice(1, -1))),
  // What a bracket holds is found with it.
  ...text.replace(BRACKET, (m) => " ".repeat(m.length)).matchAll(BARE),
];

const BETWEEN = " | ".length;

/** A sheet's row's, by the cells typed in it: a formula's result is no one's words. */
function inCells(place: Place, cells: readonly string[]): StandIn[] {
  let from = 0;
  return cells.flatMap((cell, column) => {
    const start = from;
    from += cell.length + BETWEEN;
    if (place.formulas?.has(column) === true) return [];
    return found(cell).map((m) => ({ place, at: start + m.index, text: m[0], column }));
  });
}

const standInsOf = (places: readonly Place[]): StandIn[] =>
  places.flatMap((place) => {
    if (place.kind === "unseen" || place.computed === true) return [];
    if (place.ats !== undefined) return inCells(place, place.cells ?? []);
    return found(place.text).map((m) => ({ place, at: m.index, text: m[0], column: null }));
  });

/** A prompt of the file's own, for a person to fill in: "[dd/mm/yyyy]", "[to confirm]", "(Photo ?)". */
const PROMPT = /(?<![\p{L}\p{N}\]/])\[[^[\]\n]{2,40}\](?!\()|\([^()\n]{0,30}\?\)/gu;
export const promptsIn = (text: string): string[] => text.match(PROMPT) ?? [];
const NAMED = String.raw`\s?\p{L}[\p{L}\p{N} _.'’/&-]{1,38}`;
/** The same, and the gap that a contract or a program's template has: "[●]", "{{client_name}}", "<Client name>". */
const GAP = new RegExp(String.raw`${PROMPT.source}|\[[●•■]\]|\{{1,2}${NAMED}\}{1,2}|<{1,2}${NAMED}>{1,2}`, "gu");

/** What a number's format has in brackets: "[>10]", "[$-409]", and hours past a day's, as in "[hh]:mm". */
const FORMAT = /^\[[^\p{L}]*\d[^\p{L}]*\]|^\[(?:h+|m+|s+)\](?=:(?:mm?|ss?)\b|\.0)/iu;
const isFormat = ({ input, index }: RegExpExecArray): boolean => FORMAT.test(input.slice(index));

/** Alike prompts filled in from which one left is an oversight, or still open. */
const FILLED = 2;

/** Whom or what a whole file is about, so that one filled in tells what the others say. */
const ONE: ReadonlySet<string> = new Set(
  "borrower lender client customer company tenant landlord lessee lessor seller buyer vendor purchaser supplier contractor employer employee insured insurer licensor licensee owner organisation organization charity trust school council project event leietaker utleier oppdragsgiver kunde bedrift selskap firma auftraggeber auftragnehmer mieter vermieter verkäufer käufer darlehensnehmer locataire bailleur société acheteur vendeur emprunteur cliente empresa arrendatario arrendador sociedad azienda klant huurder verhuurder opdrachtgever".split(
    " ",
  ),
);
const LITTLE = /^(?:the|your|insert|full|legal|name|names?of|of|s)$/u;
/** Whether a prompt asks for such a one by name: "[Borrower]", "[Client's name]", "{{client_name}}"; not "[Client address]". */
function asksOne(prompt: string): boolean {
  const words = (prompt.toLowerCase().match(/\p{L}+/gu) ?? []).filter((w) => !LITTLE.test(w));
  return words.length === 1 && ONE.has(words[0] ?? "");
}
/** Words round a prompt from which its line says something of the one it asks for, and is no label of a list. */
const SAYS = 3;
/** What of a line stands beside a prompt, up to the next. */
const NEAR = 40;
/** The words longer than a name. */
const NAME = 80;

/** What `written`, the lines that are new, have in place of a prompt of an old one; null where none is that line. */
function putFor({ place: { text }, at, text: prompt }: StandIn, written: readonly Place[]): string | null {
  const before = text.slice(0, at).split(GAP).at(-1)?.slice(-NEAR) ?? "";
  const after = text.slice(at + prompt.length).split(GAP)[0]?.slice(0, NEAR) ?? "";
  if (!/\p{L}{3}/u.test(before + after)) return null;
  for (const p of written) {
    const from = p.text.indexOf(before);
    const to = after === "" ? p.text.length : p.text.indexOf(after, from + before.length);
    const put = from < 0 || to < 0 ? "" : p.text.slice(from + before.length, to).trim();
    if (/\p{L}{2}/u.test(put) && put.length <= NAME && !put.includes(" | ") && put.match(GAP) === null) return put;
  }
  return null;
}

/** Whether what stands at `at` of a sheet's row is a formula's result, which is no one's words. */
function isWorkedOut({ cells = [], formulas }: Place, at: number): boolean {
  let end = 0;
  const column = formulas === undefined || formulas.size === 0 ? -1 : cells.findIndex((cell) => at < (end += cell.length + BETWEEN));
  return column >= 0 && formulas?.has(column) === true;
}
const promptsOf = (places: readonly Place[]): StandIn[] =>
  places.flatMap((place) =>
    place.kind === "unseen" || place.computed === true ? [] : [...place.text.matchAll(GAP)].filter((m) => !isFormat(m) && !isWorkedOut(place, m.index)).map((m) => ({ place, at: m.index, text: m[0], column: null })),
  );
/** Whether it is "${owner}" in a workbook that has a cell of that name, as a survey's form does: a program reads it, and nobody fills it in. */
function isReference({ place, at, text }: StandIn, all: readonly Place[]): boolean {
  if (!place.text.startsWith("${", at - 1)) return false;
  const name = text.replace(/[{}]/gu, "").trim();
  return all.some((p) => p.cells?.some((c) => c.trim() === name) === true);
}
/** What stands round the prompts of a place, "" for too little to know it by. */
const roundIt = (text: string): string => {
  const rest = text.split(GAP).reduce((a, b) => (b.length > a.length ? b : a), "").trim();
  return /\p{L}{3}/u.test(rest) ? rest : "";
};

/** A place's words, a row's without the empty cells after them: a sheet may have more columns now. */
const cellsOf = ({ text }: Place): string => text.replace(/[ |]+$/u, "");

export interface PromptLeft extends StandIn {
  /** How many that read the same were filled in. */
  readonly filled: number;
  /** What stands in place of each of them, where that is known for the one left too; else null. */
  readonly as: string | null;
}

/** The prompts still there where at least as many of the same words were filled in, or one of those that all ask for the one the file is about. */
export function promptsLeft(before: readonly Place[], after: readonly Place[]): PromptLeft[] {
  const [had, now] = [before, after].map((places) => Map.groupBy(promptsOf(places).filter((s) => !isReference(s, after)), (s) => s.text));
  // A line that read so before is another one with the same words round it, and nobody filled it in.
  const old = new Set(before.map(cellsOf));
  const written = after.filter((p) => !old.has(cellsOf(p)));
  return [...(now ?? [])].flatMap(([text, left]) => {
    // One whose whole line stands there as it did is not filled in, though a new line has the words round it too.
    const stands = new Map([...Map.groupBy(left, (s) => cellsOf(s.place))].map(([line, all]) => [line, new Set(all.map((s) => s.place)).size]));
    const open = [...Map.groupBy(had?.get(text) ?? [], (s) => s.place)].filter(([place]) => {
      const line = cellsOf(place);
      const still = stands.get(line) ?? 0;
      stands.set(line, still - 1);
      return still <= 0;
    });
    // A paragraph may hold several, some of them filled in now.
    const filled = open.reduce((sum, [place, all]) => {
      const round = roundIt(place.text);
      const is = round === "" ? undefined : written.filter((p) => p.text.includes(round)).map((p) => p.text.split(text).length - 1);
      return sum + (is === undefined || is.length === 0 ? 0 : Math.max(0, all.length - Math.min(...is)));
    }, 0);
    const puts = new Set(asksOne(text) ? (had?.get(text) ?? []).flatMap((s) => putFor(s, written) ?? []) : []);
    const [as = null] = puts.size === 1 ? puts : [];
    if (filled >= FILLED && filled >= left.length) return left.map((s) => ({ ...s, filled, as }));
    const says = as === null ? [] : left.filter((s) => (s.place.text.split(GAP).join(" ").match(/\p{L}+/gu) ?? []).length >= SAYS);
    return says.map((s) => ({ ...s, filled: Math.max(1, filled), as }));
  });
}

/** What a template says of itself to whoever fills it in: "Delete this note before the review", "Diesen Hinweis vor dem Versand löschen". */
const ITSELF = new RegExp(
  [
    String.raw`(?<!\p{L})(?:delete|remove)\s+(?:this|these)\s+(?:\p{L}+\s+)?(?:notes?|text|lines?|paragraphs?|sentences?|slides?|pages?|box|sections?|guidance|instructions?|tables?|rows?|comments?|tips?|blocks?|sheet|tab|examples?|words)`,
    String.raw`(?<!\p{L})(?:slett|slet|fjern|ta bort|radera)\s+(?:denne|dette|disse|den här|detta)`,
    String.raw`(?<!\p{L})diese[nrs]?\s+\p{L}+\s+(?:[^.\n]{0,40}\s)?(?:löschen|entfernen)`,
    String.raw`(?<!\p{L})(?:supprime[rz]|efface[rz])\s+(?:ce|cet|cette|ces)`,
    String.raw`(?<!\p{L})(?:eliminar|elimine|borrar|borre|suprimir)\s+(?:este|esta|estos|estas)`,
  ].map((r) => `(?:${r})(?!\\p{L})`).join("|"),
  "iu",
);
/** Whether words ask to be taken out once a template is filled in. */
export const isGuidance = (text: string): boolean => ITSELF.test(text);
/** Of its prompts so many are left at most, one in so many, where a template is filled in and not still in work. */
const OPEN = 4;

/** The sentences that tell whoever fills a template in to take them out, still there once that is done. */
export function guidanceLeft(before: readonly Place[], after: readonly Place[]): StandIn[] {
  const [had, left] = [before, after].map((places) => promptsOf(places).length);
  if (had === undefined || left === undefined || had - left < FILLED || left * OPEN > had) return [];
  const old = new Set(before.flatMap((p) => sentencesOf(p.text)));
  return after.flatMap((place) =>
    place.kind === "unseen" || place.computed === true ? [] : sentencesOf(place.text).filter((s) => isGuidance(s) && old.has(s)).map((text) => ({ place, at: place.text.indexOf(text), text, column: null })),
  );
}
const sentencesOf = (text: string): string[] => text.split(/(?<=[.!?])\s+|\n+|\s\|\s/u).map((s) => s.trim()).filter((s) => s !== "");

/** What says openly that something is not known yet, "TBC", which an honest file may hold; "" for words nobody means to
 *  leave, "[Name]", "XX" or filler Latin. */
export const openIn = (s: Pick<StandIn, "text">): string => /\b(?:tbc|tbd|tba)\b/iu.exec(s.text)?.[0].toUpperCase() ?? "";

/** What one text holds that nobody means to leave. */
export const leftIn = (text: string): string[] => found(text).flatMap((m) => (openIn({ text: m[0] }) === "" ? [m[0]] : []));

/** Whether a file is one to fill in by its name, as "Risk review - blank template.docx" and "Risk review.dotx" are: words that ask for others are what it is for. */
export const toFillIn = (name: string): boolean =>
  /\.(?:do|xl|po)t[xm]$/iu.test(name) ||
  /(?<!\p{L})(?:templates?|blank|\p{L}*vorlage|muster|mod[eè]le|modelo|plantilla|modello|sjabloon|skabelon|szablon)(?!\p{L})/iu.test(name);

/** "Lease - clean.docx", "clean_lease v2.docx", "Lease (clean copy).docx"; not "Cleaning.docx". */
const CLEAN = /(?<![\p{L}\p{N}])clean(?![\p{L}\p{N}])/iu;
/** Whether a file made from another is by its name the clean copy of it, with no change and no comment of the review; the old name with the word in it may be of clean air. */
export const isCleanCopy = (names: { readonly was: string; readonly now: string }): boolean => names.was !== "" && CLEAN.test(names.now) && !CLEAN.test(names.was);

const DRAFT = /(?<![\p{L}\p{N}])(?:drafts?|redlined?|marked[ -]?up|mark-?up|tracked|commented|(?:for|in) review)(?![\p{L}\p{N}])/iu;
/** Whether a file made from a draft is by its name none any more: "Lease - draft.docx" and "Lease.docx". */
export const leavesDraft = (names: { readonly was: string; readonly now: string }): boolean => DRAFT.test(names.was) && !DRAFT.test(names.now);

/** Those `after` holds where `before` held none. */
export function standInsIn(before: readonly Place[], after: readonly Place[]): StandIn[] {
  const now = standInsOf(after);
  return now.length === 0 || now.length > MOST_LEFT || standInsOf(before).length > 0 ? [] : now;
}
