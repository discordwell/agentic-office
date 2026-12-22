// What a table of contents held before a save changed the file, which a rebuild follows: the kinds of paragraph it had
// entries for, by style, own outline level and whether a list numbers them, and those its switches name that it had
// none for, such as clauses whose whole text is in a heading style. Word's switches alone would take both in, and
// leave out a heading that lost its outline level. A table few of whose entries are the file's own words, such as a
// template's, held nothing to go by. Its numbers are written as it wrote them. Where they are not the numbers the
// file's lists give and nothing else in it is out of date, the core cannot number it, so it is left as it is; so is one
// whose field ends above lines that go on listing its headings, which an update would list twice.
import type { OpenDocument } from "@agentic-office/contracts";
import type { ContentsHeld } from "@agentic-office/types";
import { viewOf } from "../projection/view.ts";
import { paragraphStyleName, type StyleSheet } from "../styles/index.ts";
import type { ViewBlock } from "../projection/model.ts";
import type { WPara } from "../wml/index.ts";
import { tocFields, type TocField } from "./fields.ts";
import { candidates, levelOf, type Candidate } from "./headings.ts";
import { leadBefore, words } from "./parted.ts";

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
}

/** Each entry's paragraph: one its switches name before any other, after the entry before's before any. */
function matches(f: TocField, sheet: StyleSheet, all: readonly Candidate[]): (Match | null)[] {
  const texts = all.map((c) => words(c.text));
  const named = all.map((c) => levelOf(f.switches, sheet, c.para) !== null);
  const used = new Set<number>();
  let from = 0;
  return f.entries.map((e): Match | null => {
    const shown = words(e.words);
    const fits = (k: number): string | null =>
      used.has(k) ? null : leadBefore(shown, all[k]?.label?.trim() ?? "", texts[k] ?? "");
    const order = [true, false].flatMap((n) => [
      ...all.keys().filter((k) => named[k] === n && k >= from),
      ...all.keys().filter((k) => named[k] === n && k < from),
    ]);
    const at = order.find((k) => fits(k) !== null);
    const c = at === undefined ? undefined : all[at];
    if (at === undefined || c === undefined) return null;
    const lead = fits(at) ?? "";
    used.add(at);
    from = at + 1;
    return { c, at, level: e.level, shown, lead, page: e.page };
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

/** Why the core cannot number the table `found` matched, or null. */
function unnumbered(found: readonly Match[], uptodate: boolean): string | null {
  for (const m of found) {
    const label = m.c.label?.trim() ?? "";
    if (m.lead === "" || bareOf(m.lead) === bareOf(label)) continue;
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
function heldBy(f: TocField, sheet: StyleSheet, blocks: readonly ViewBlock[]): ContentsHeld {
  const none = { ...NOTHING_HELD, instr: f.instr };
  if (f.unsupported !== null) return none;
  const own = new Set(f.paras.map((p) => p.at));
  const all = candidates(blocks).filter((c) => !own.has(c.para.at) && words(c.text) !== "");
  if (listedUnder(f, sheet, all)) return { ...none, off: LISTED_UNDER };
  const tried = matches(f, sheet, all);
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
  const takes: { kind: string; level: number; numbers: Numbers }[] = [];
  const keeps: { text: string; level: number }[] = [];
  for (const [kind, ms] of kinds) {
    const level = ms[0]?.level ?? null;
    if (level === null || ms.some((m) => m.level !== level)) continue;
    if (ms.some((m) => isNamed(m.c)) || (ms.length > 1 && !missed(kind)))
      takes.push({ kind, level, numbers: numbersOf(ms, uptodate) });
    else keeps.push(...ms.map((m) => ({ text: words(m.c.text), level })));
  }
  const pages = found.map((m) => ({ text: words(m.c.text), page: m.page }));
  const off = unnumbered(found, uptodate);
  return { instr: f.instr, takes, keeps, leaves: [...leaves], pages, off };
}

/** What each table of contents of the body holds, in reading order. */
export function contentsHeld(doc: OpenDocument): ContentsHeld[] {
  const view = viewOf(doc);
  const story = view.wdoc.stories.find((s) => s.scope === "body");
  const blocks = view.stories.find((s) => s.scope === "body")?.blocks ?? [];
  if (story === undefined) return [];
  const sheet = view.wdoc.sheet;
  const name = (p: WPara): string => paragraphStyleName(sheet, p.styleId);
  return tocFields(story.named, story.blocks, name).map((f) => heldBy(f, sheet, blocks));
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
