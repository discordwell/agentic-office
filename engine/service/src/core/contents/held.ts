// What a table of contents held before a save changed the file, which a rebuild follows: the kinds of paragraph it had
// entries for, by style, own outline level and whether a list numbers them, and those its switches name that it had
// none for, such as clauses whose whole text is in a heading style. Word's switches alone would take both in, and
// leave out a heading that lost its outline level. A table few of whose entries are the file's own words, such as a
// template's, held nothing to go by. Its numbers are written as it wrote them. Where they are not the numbers the
// file's lists give and nothing else in it is out of date, the core cannot number it, so it is left as it is; so is one
// whose field ends above lines that go on listing its headings, which an update would list twice.
import type { OpenDocument } from "@agentic-office/contracts";
import { atOnce, type Steps } from "@agentic-office/contracts/turns";
import type { ContentsHeld } from "@agentic-office/types";
import { viewSteps } from "../projection/view.ts";
import { paragraphStyleName, type StyleSheet } from "../styles/index.ts";
import type { ViewBlock } from "../projection/model.ts";
import type { Story, WPara } from "../wml/index.ts";
import { tocFields, type TocField } from "./fields.ts";
import { candidates, levelOf, type Candidate } from "./headings.ts";
import { leadBefore, startOf, words } from "./parted.ts";

type Numbers = ContentsHeld["takes"][number]["numbers"];

export const NOTHING_HELD: ContentsHeld = {
  instr: "",
  takes: [],
  keeps: [],
  leaves: [],
  pages: [],
  off: null,
};

export const kindOf = (c: Candidate): string =>
  `${c.para.styleId ?? ""}|${c.para.outlineLvl ?? ""}|${c.label === null ? "" : "numbered"}`;

const bareOf = (number: string): string => number.replace(/\.$/u, "");
/** The figures and letters of a number, without what stands round them. */
const signless = (number: string): string => number.replace(/[^\p{L}\p{N}]+/gu, " ").trim();

/** The level a rebuild lists `c` at, its words `text`, where the switches give it `named`; null to leave it out. */
export function levelHeld(
  held: ContentsHeld,
  c: Candidate,
  text: string,
  named: number | null,
): number | null {
  const kind = kindOf(c);
  const kept = held.keeps.find((k) => k.text === text);
  if (kept !== undefined) return kept.level;
  return held.leaves.includes(kind)
    ? null
    : (held.takes.find((t) => t.kind === kind)?.level ?? named);
}

/** The number a rebuild writes before `c`'s words, "" for none. */
export function numberShown(held: ContentsHeld, c: Candidate): string {
  const label = c.label?.trim() ?? "";
  const numbers = held.takes.find((t) => t.kind === kindOf(c))?.numbers ?? "whole";
  return numbers === "whole" ? label : numbers === "bare" ? bareOf(label) : "";
}

interface Match {
  readonly c: Candidate;
  readonly at: number;
  readonly level: number | null;
  readonly shown: string;
  /** The number the entry shows, "" for none. */
  readonly lead: string;
  readonly page: string;
  /** How the entry starts, where not as its heading does. */
  readonly start: ReturnType<typeof startOf>;
}

/** The last word of a paragraph, which its entry ends in. */
const tail = (text: string): string => text.slice(text.lastIndexOf(" ") + 1);

/**
 * Each entry's paragraph: one whose number it writes as the heading has it before one whose number it writes in a form
 * of its own; of those one its switches name before any other, after the entry before's before any.
 */
function matches(f: TocField, sheet: StyleSheet, all: readonly Candidate[]): (Match | null)[] {
  const texts = all.map((c) => words(c.text));
  const byTail = Map.groupBy(texts.keys(), (k) => tail(texts[k] ?? ""));
  const named = all.map((c) => levelOf(f.switches, sheet, c.para) !== null);
  const used = new Set<number>();
  let from = 0;
  return f.entries.map((e): Match | null => {
    const shown = words(e.words);
    // Those whose last word the entry's last word ends in, and no other can be its paragraph.
    const last = tail(shown);
    const ends = [...last].map((_, k, chars) => chars.slice(k).join("")).flatMap((end) => byTail.get(end) ?? []).sort((a, b) => a - b);
    const order = [true, false].flatMap((n) => [
      ...ends.filter((k) => named[k] === n && k >= from),
      ...ends.filter((k) => named[k] === n && k < from),
    ]);
    let best: Match | null = null;
    for (const at of order) {
      const [c, text] = [all[at], texts[at]];
      if (c === undefined || text === undefined || used.has(at)) continue;
      const label = c.label?.trim() ?? "";
      const lead = leadBefore(shown, label, text);
      const start = startOf(e, label, text);
      if (lead === null && start === null) continue;
      // A number that is not its own, as before a cell of the heading's words, does not take the entry from the heading.
      const others = lead !== null && lead !== "" && signless(lead) !== signless(label);
      if (best !== null && (start !== null || others)) continue;
      best = { c, at, level: e.level, shown, lead: lead ?? "", page: e.page, start };
      if (start === null) break;
    }
    if (best === null) return null;
    used.add(best.at);
    from = best.at + 1;
    return best;
  });
}

/** How the entries of one kind write their numbers; one with none is only behind, unless the table is `uptodate`. */
function numbersOf(own: readonly Match[], uptodate: boolean): Numbers {
  const labelled = own.filter((m) => (m.c.label?.trim() ?? "") !== "");
  if (labelled.length === 0) return "whole";
  if (labelled.every((m) => m.lead === "")) return uptodate ? "none" : "whole";
  const bare = (m: Match): boolean => {
    const label = m.c.label?.trim() ?? "";
    return m.lead !== label && m.lead === bareOf(label);
  };
  return labelled.every(bare) ? "bare" : "whole";
}

/** How the entries start that do not start as their headings do; without their numbers only where none has one. */
function startsOf(found: readonly Match[]): NonNullable<ContentsHeld["starts"]> {
  const all = found.flatMap((m) => (m.start === null ? [] : [m.start]));
  const out = all.filter(
    (s) => s.as !== "" || all.every((x) => x.level !== s.level || x.of !== s.of || x.as === ""),
  );
  return [...new Map(out.reverse().map((s) => [`${s.level}|${s.of}`, s])).values()];
}

/** Why the core cannot number the table `found` matched, or null. */
function unnumbered(found: readonly Match[], uptodate: boolean): string | null {
  for (const m of found) {
    const label = m.c.label?.trim() ?? "";
    if (m.lead === "" || signless(m.lead) === signless(label)) continue;
    const text = words(m.c.text);
    if (m.c.uncounted) return `it shows "${m.shown}", a number of a form ao does not work out`;
    if (uptodate)
      return `it shows "${m.shown}" where the file's numbering gives "${`${label} ${text}`.trim()}"`;
  }
  return null;
}

/** Why a table whose entries go on under its field is left as it is. */
export const LISTED_UNDER =
  "the lines under its field go on listing its headings, so type over those: an update, in Word too, would list them twice";

/** Whether lines under the field show headings its switches name that its own entries do not. */
function listedUnder(f: TocField, sheet: StyleSheet, all: readonly Candidate[]): boolean {
  if (f.under.length === 0) return false;
  const own = new Set(f.entries.map((e) => words(e.words)));
  const named = all.filter((c) => levelOf(f.switches, sheet, c.para) !== null);
  return f.under.some((e) => {
    const shown = words(e.words);
    const names = (c: Candidate): boolean =>
      leadBefore(shown, c.label?.trim() ?? "", words(c.text)) !== null;
    return !own.has(shown) && named.some(names);
  });
}

/** What the table `f` of the body holds, the file's own state being the one before the save. */
function* heldBy(f: TocField, sheet: StyleSheet, blocks: readonly ViewBlock[]): Steps<ContentsHeld> {
  const none = { ...NOTHING_HELD, instr: f.instr };
  if (f.unsupported !== null || f.switches.captions !== null) return none;
  const all = candidates(f, blocks);
  yield;
  if (listedUnder(f, sheet, all)) return { ...none, off: LISTED_UNDER };
  yield;
  const tried = matches(f, sheet, all);
  yield;
  const found = tried.filter((m) => m !== null);
  if (found.length === 0 || found.length * 2 < tried.length) return none;
  const isNamed = (c: Candidate): boolean => levelOf(f.switches, sheet, c.para) !== null;
  const at = new Set(found.map((m) => m.at));
  const kinds = Map.groupBy(found, (m) => kindOf(m.c));
  const missed = (kind: string): boolean => all.some((c, k) => kindOf(c) === kind && !at.has(k));
  const leaves = new Set(all.filter(isNamed).map(kindOf).filter((k) => !kinds.has(k)));
  const uptodate =
    found.length === tried.length &&
    found.every((m, k) => k === 0 || (found[k - 1]?.at ?? -1) < m.at) &&
    all.every((c, k) => at.has(k) || !isNamed(c) || leaves.has(kindOf(c)));
  // The levels of styles that \t names as the file does not: what is listed there is in such a style.
  const abroad = new Set([...f.switches.styles].flatMap(([name, level]) => (hasStyle(sheet, name) ? [] : [level])));
  const takes: { kind: string; level: number; numbers: Numbers }[] = [];
  const keeps: { text: string; level: number }[] = [];
  for (const [kind, ms] of kinds) {
    const level = ms[0]?.level ?? null;
    if (level === null || ms.some((m) => m.level !== level)) continue;
    if (ms.some((m) => isNamed(m.c)) || ((ms.length > 1 || abroad.has(level)) && !missed(kind)))
      takes.push({ kind, level, numbers: numbersOf(ms, uptodate) });
    else keeps.push(...ms.map((m) => ({ text: words(m.c.text), level })));
  }
  const pages = found.map((m) => ({ text: words(m.c.text), page: m.page }));
  const off = unnumbered(found, uptodate);
  const starts = startsOf(found);
  return { instr: f.instr, takes, keeps, leaves: [...leaves], pages, starts, off };
}

/**
 * The table with the level of each entry whose style tells none, as where its entries are plain paragraphs with a tab
 * stop: that of the heading it shows, else that of an entry with its style and indent.
 */
function levelled(f: TocField, sheet: StyleSheet, blocks: readonly ViewBlock[]): TocField {
  if (f.entries.every((e) => e.level !== null)) return f;
  const some = { ...f, entries: f.entries.map((e) => ({ ...e, level: e.level ?? 0 })) };
  const named = candidates(f, blocks).filter((c) => levelOf(f.switches, sheet, c.para) !== null);
  const found = matches(some, sheet, named);
  const look = (p: WPara): string => [p.styleId, p.para.left ?? 0, p.para.first ?? 0].join("|");
  const levels = f.entries.map((e, k) => {
    const c = found[k]?.c;
    return e.level ?? (c === undefined ? null : levelOf(f.switches, sheet, c.para));
  });
  const like = new Map(f.entries.flatMap((e, k) => (levels[k] == null ? [] : [[look(e.para), levels[k]] as const])));
  const entries = f.entries.map((e, k) => ({ ...e, level: levels[k] ?? like.get(look(e.para)) ?? null }));
  return { ...f, entries };
}

const hasStyle = (sheet: StyleSheet, name: string): boolean => [...sheet.byId.values()].some((s) => s.name?.toLowerCase() === name);

/** "Heading" in the names that Word's other languages give its heading styles, as "Überschrift 1". */
const HEADING: ReadonlySet<string> = new Set(
  "überschrift titre título titolo kop rubrik overskrift otsikko nagłówek nadpis naslov címsor titlu заголовок επικεφαλίδα başlık 見出し 标题 標題 제목 כותרת عنوان".split(" "),
);

/**
 * The table with the heading styles that its \t names in another language by their names in the file: the switch keeps
 * the words of the Word it was made in, "Überschrift 2;2", and a file names Word's own styles in English.
 */
function inFileNames(f: TocField, sheet: StyleSheet): TocField {
  const own = [...f.switches.styles].map(([name, level]): [string, number] => {
    const [, word = "", digit] = /^(\D+?)[ \u00a0]?([1-9])$/u.exec(name) ?? [];
    return [HEADING.has(word) && !hasStyle(sheet, name) ? `heading ${digit}` : name, level];
  });
  return { ...f, switches: { ...f.switches, styles: new Map(own) } };
}

/** The tables of contents of the body `story`, whose view is `blocks`, each entry with its level. */
export function contentsIn(story: Story, sheet: StyleSheet, blocks: readonly ViewBlock[]): TocField[] {
  const name = (p: WPara): string => paragraphStyleName(sheet, p.styleId);
  return tocFields(story.named, story.blocks, name).map((f) => levelled(inFileNames(f, sheet), sheet, blocks));
}

const HELD = new WeakMap<OpenDocument, readonly ContentsHeld[]>();

/** What each table of contents of the body holds, in reading order. */
export const contentsHeld = (doc: OpenDocument): readonly ContentsHeld[] => HELD.get(doc) ?? atOnce(heldSteps(doc));

/** As contentsHeld, in steps. */
export function* heldSteps(doc: OpenDocument): Steps<readonly ContentsHeld[]> {
  const held = HELD.get(doc) ?? (yield* heldIn(doc));
  HELD.set(doc, held);
  return held;
}

function* heldIn(doc: OpenDocument): Steps<ContentsHeld[]> {
  const view = yield* viewSteps(doc);
  const story = view.wdoc.stories.find((s) => s.scope === "body");
  const blocks = view.stories.find((s) => s.scope === "body")?.blocks ?? [];
  if (story === undefined) return [];
  const sheet = view.wdoc.sheet;
  const out: ContentsHeld[] = [];
  for (const f of contentsIn(story, sheet, blocks)) {
    yield;
    out.push(yield* heldBy(f, sheet, blocks));
  }
  return out;
}

/** The held state of the table `f`, the nth of the file's with its instruction, among those before the save. */
export const heldFor = (
  held: readonly ContentsHeld[],
  f: TocField,
  fields: readonly TocField[],
): ContentsHeld => {
  const nth = fields.filter((x) => x.instr === f.instr).indexOf(f);
  return held.filter((h) => h.instr === f.instr)[nth] ?? NOTHING_HELD;
};
