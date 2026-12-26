// A table that a change put into a Word file and that has no lines, where every table the file had has them: what a script
// adds has the look of its library, no lines and no word of them. A signature block and a list of labels are set without lines on
// purpose, so only one of figures or words under headings is named.
import type { OpenDocument } from "@agentic-office/contracts";
import { bagOf, similarity } from "../../core/compare/align.ts";
import { outermost, sectionProps, setupOf, type WTable } from "../../core/index.ts";
import { cut, type Finding } from "./things.ts";
import { linesOf } from "./word-dress.ts";
import { allWords } from "./word-tokens.ts";
import { wordRead, type WordRead } from "./word-read.ts";
import { wordsOf } from "./word-words.ts";

/** Twentieths of a point, in which a page is measured. */
const TWIPS = 20;
/** The fewest tables that show how a file sets them, the fewest rows of one that counts, and the share of its cells that hold words. */
const [OTHERS, ROWS, FILLED] = [2, 3, 0.8];
/** Two tables whose words are this much the same are one. */
const SAME = 0.5;
const FIGURES = /\p{N}/u;
/** A label to write beside, or a line to write on. */
const LABEL = /:$|_{3}|\.{5}/u;

interface Table {
  readonly table: WTable;
  readonly name: string;
  readonly words: string;
  /** Whether words stand over a column of figures. */
  readonly headed: boolean;
  readonly bare: boolean;
  readonly lined: boolean;
}

/** The tables of the text that hold words under headings. */
function tablesIn(read: WordRead): Table[] {
  const body = read.view.wdoc.stories.find((s) => s.scope === "body");
  if (body === undefined) return [];
  const [n, { lined, shaded }] = [body.named, linesOf(read, body.named)];
  return body.blocks.flatMap((t): Table[] => {
    if (t.k !== "tbl" || t.rows.length < ROWS) return [];
    const rows = t.rows.map((r) => r.cells.map((c) => allWords(n, c.at)));
    const [head = [], cells] = [rows[0], rows.flat()];
    const heads = head.length > 1 && head.every((w) => w !== "") && new Set(head).size === head.length;
    if (!heads || cells.some((w) => LABEL.test(w)) || cells.filter((w) => w !== "").length < FILLED * cells.length) return [];
    const has = lined(t);
    // One that says itself that it has none is so as a wish.
    const told = ["w:tblBorders", "w:tcBorders"].some((name) => outermost(n, t.at, name).length > 0);
    const headed = head.some((h, c) => !FIGURES.test(h) && rows.slice(1).every((r) => FIGURES.test(r[c] ?? "")));
    return [{ table: t, headed, name: head.join(" | "), words: cells.join(" "), lined: has, bare: !has && !told && !shaded(t) }];
  });
}

/** More rows than this may run over a page, and the least height of a line for each point of its size. */
const [OVER_PAGES, LINE] = [40, 1.15];

/** Whether the table is higher than any page of the file, each of its rows taken for one line of its smallest words. */
function isOverPages(read: WordRead, { table }: Table): boolean {
  const body = read.view.wdoc.stories.find((s) => s.scope === "body");
  if (body === undefined || table.rows.length <= OVER_PAGES) return false;
  const [from, to] = [table.at, body.named.t.pair[table.at] ?? table.at];
  const sizes = read.paras.filter((p) => p.para.at > from && p.para.at < to).flatMap(wordsOf).map((w) => w.look.size);
  const pages = sectionProps(body.named).map((at) => setupOf(body.named, at)).map((s) => (s.height - s.margins.top - s.margins.bottom) / TWIPS);
  return sizes.length > 0 && table.rows.length * LINE * Math.min(...sizes) > Math.max(...pages);
}

/** The tables that run over pages with nothing over their columns there: new ones, and those whose first row stood again on each page before. By the file's marks alone, for one whose pages cannot be drawn. */
export function headlessTables(was: OpenDocument | null, now: OpenDocument): Finding[] {
  const read = wordRead(now);
  const long = tablesIn(read).filter((t) => t.table.rows[0]?.header !== true && isOverPages(read, t));
  if (long.length === 0) return [];
  const old = was === null ? [] : tablesIn(wordRead(was));
  return long.flatMap((t): Finding[] => {
    const same = old.find((o) => o.name === t.name) ?? old.find((o) => similarity(bagOf(o.words), bagOf(t.words)) >= SAME);
    // The labels that a script makes of a list hold its words, and their first one is no heading.
    const isMeant = (t.headed || same?.name === t.name) && (same === undefined || same.table.rows[0]?.header === true);
    return !isMeant
      ? []
      : [{ key: `headless table ${t.name}`, at: `the table "${cut(t.name)}"`, seen: `its ${t.table.rows.length} rows run over pages, and its first row stands on the first of them alone`, fix: "Repeat its first row at the top of each page (w:tblHeader in that row's w:trPr)", rank: 2 }];
  });
}

export function bareTables(was: WordRead, now: WordRead): Finding[] {
  const bare = tablesIn(now).filter((t) => t.bare);
  if (bare.length === 0) return [];
  const old = tablesIn(was);
  if (old.length < OTHERS || old.some((t) => !t.lined)) return [];
  const others = tablesIn(now).filter((t) => t.lined);
  const fresh = bare.filter((t) => !old.some((o) => similarity(bagOf(o.words), bagOf(t.words)) >= SAME));
  if (others.length < OTHERS) return [];
  const styles = new Set(others.map((t) => t.table.styleId));
  const [id] = styles;
  const name = styles.size === 1 && id != null ? now.view.wdoc.sheet.byId.get(id)?.name : undefined;
  return fresh.map((t) => ({
    key: `bare table ${t.name}`,
    at: `the table "${cut(t.name)}"`,
    seen: `it has no lines, where the file's ${others.length} other tables have them`,
    fix: name === undefined ? "Give it the lines that they have" : `Give it their table style, "${name}", or the lines that they have`,
    rank: 2,
  }));
}

/** The tables that had lines and have none now, nor say that they have none: a script made them anew. */
export function lostLines(was: WordRead, now: WordRead): Finding[] {
  const bare = tablesIn(now).filter((t) => t.bare);
  if (bare.length === 0) return [];
  const old = tablesIn(was).map((t) => ({ ...t, bag: bagOf(t.words) }));
  return bare.flatMap((t): Finding[] => {
    const bag = bagOf(t.words);
    const [o] = old.map((x) => ({ x, like: similarity(x.bag, bag) })).filter(({ like }) => like >= SAME).toSorted((a, b) => b.like - a.like);
    if (o === undefined || !o.x.lined) return [];
    const id = o.x.table.styleId;
    const name = id == null || id === t.table.styleId ? undefined : now.view.wdoc.sheet.byId.get(id)?.name;
    return [{
      key: `lines lost ${t.name}`,
      at: `the table "${cut(t.name)}"`,
      seen: "it had lines and has none now",
      fix: name === undefined ? "Give it the lines that it had (the w:tblBorders of the old table's w:tblPr)" : `Give it its table style again, "${name}"`,
      rank: 2,
    }];
  });
}
