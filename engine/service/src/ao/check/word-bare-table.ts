// A table that a change put into a Word file and that has no lines, where every table the file had has them: what a script
// adds has the look of its library, no lines and no word of them. A signature block and a list of labels are set without lines on
// purpose, so only one of figures or words under headings is named.
import { bagOf, similarity } from "../../core/compare/align.ts";
import { outermost, type WTable } from "../../core/index.ts";
import { cut, type Finding } from "./things.ts";
import { linesOf } from "./word-dress.ts";
import { allWords } from "./word-tokens.ts";
import type { WordRead } from "./word-read.ts";

/** The fewest tables that show how a file sets them, the fewest rows of one that counts, and the share of its cells that hold words. */
const [OTHERS, ROWS, FILLED] = [2, 3, 0.8];
/** Two tables whose words are this much the same are one. */
const SAME = 0.5;
/** A label to write beside, or a line to write on. */
const LABEL = /:$|_{3}|\.{5}/u;

interface Table {
  readonly table: WTable;
  readonly name: string;
  readonly words: string;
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
    return [{ table: t, name: head.join(" | "), words: cells.join(" "), lined: has, bare: !has && !told && !shaded(t) }];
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
