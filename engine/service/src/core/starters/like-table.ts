// The table a document's tables look like most, for a file made like it (like.ts, DocPolicy.ownTable): of the body's
// tables of two rows or more that draw lines or set their first row apart, the first of the look most of them have. It
// is kept as a main part's markup of that one table, its first two rows with one paragraph a cell, and none of its
// words: each cell holds a stand-in of its kind, a figure in a column of figures.
import type { WDoc } from "../wml/index.ts";
import { child, children, type Named, type WCell, type WRow, type WTable } from "../wml/index.ts";
import { headed, linesShown } from "../ops/table-like.ts";
import { source } from "../ops/table-look-parts.ts";
import { tablesIn } from "../ops/table-fit.ts";
import { figureColumns } from "../ops/table-finish.ts";
import { wordsOf } from "../ops/table-follow.ts";
import { wAt } from "../revisions/write/xml.ts";
import { cellFill } from "../styles/para.ts";
import { firstRun } from "../ops/usual.ts";
import { tokenText } from "../xml/index.ts";

/** A cell's words that no new table's cell shares. */
const WORDS = "·words·";
const FIGURE = "1";
/** What tells of the old file or its revisions in a cell's, a paragraph's or a run's properties. */
const GONE = new Set([
  "w:cellIns",
  "w:cellDel",
  "w:cellMerge",
  "w:tcPrChange",
  "w:pPrChange",
  "w:rPrChange",
  "w:rPr",
  "w:sectPr",
  "w:ins",
  "w:del",
  "w:moveFrom",
  "w:moveTo",
]);

/** The children of `el`'s element `name` as markup in that element, those GONE left out; "" where it has none. */
function props(n: Named, el: number, name: "tcPr" | "pPr" | "rPr"): string {
  const w = wAt(n.t, el);
  const kids = children(n, child(n, el, `w:${name}`)).filter((x) => !GONE.has(n.name[x] ?? ""));
  return kids.length === 0
    ? ""
    : `<${w.el(name)}>${kids.map((x) => source(n, x)).join("")}</${w.el(name)}>`;
}

/** A cell with its own properties and one paragraph, its first with words' look, holding `text`. */
function cellLike(n: Named, cell: WCell, text: string): string {
  const w = wAt(n.t, cell.at);
  const paras = cell.blocks.flatMap((b) => (b.k === "p" ? [b] : []));
  const p = paras.find((b) => firstRun(n, b.at) >= 0) ?? paras[0];
  const run = p === undefined ? -1 : firstRun(n, p.at);
  const words = `<${w.el("r")}>${run < 0 ? "" : props(n, run, "rPr")}<${w.el("t")}>${text}</${w.el("t")}></${w.el("r")}>`;
  return `<${w.el("tc")}>${props(n, cell.at, "tcPr")}<${w.el("p")}>${p === undefined ? "" : props(n, p.at, "pPr")}${words}</${w.el("p")}></${w.el("tc")}>`;
}

/** The table's look: how alike two are. */
const lookOf = (wdoc: WDoc, n: Named, t: WTable): string =>
  [t.styleId ?? "", linesShown(wdoc.sheet, n, t), t.rows[0]?.cells.map((c) => cellFill(n, c.at))[0]].join("|");

/** Its row `r` with the row's height, whether it repeats, and a stand-in in each cell. */
function rowLike(n: Named, r: WRow, texts: readonly string[], height: boolean): string {
  const w = wAt(n.t, r.at);
  const trPr = child(n, r.at, "w:trPr");
  const kept = children(n, trPr).filter(
    (x) => n.name[x] === "w:tblHeader" || (height && n.name[x] === "w:trHeight"),
  );
  const cells = r.cells.map((c, k) => cellLike(n, c, texts[k] ?? WORDS)).join("");
  const own = kept.length === 0 ? "" : `<${w.el("trPr")}>${kept.map((x) => source(n, x)).join("")}</${w.el("trPr")}>`;
  return `<${w.el("tr")}>${own}${cells}</${w.el("tr")}>`;
}

export function tableUsed(wdoc: WDoc): string | null {
  const body = wdoc.stories.find((s) => s.scope === "body");
  if (body === undefined) return null;
  const n = body.named;
  const seen = tablesIn(body.blocks, []).filter(
    (t) => t.rows.length > 1 && (linesShown(wdoc.sheet, n, t) !== "no borders" || headed(n, t)),
  );
  const count = new Map<string, number>();
  for (const t of seen) count.set(lookOf(wdoc, n, t), (count.get(lookOf(wdoc, n, t)) ?? 0) + 1);
  const most = Math.max(0, ...count.values());
  const table = seen.find((t) => count.get(lookOf(wdoc, n, t)) === most);
  const [first, second] = table?.rows ?? [];
  if (table === undefined || first === undefined || second === undefined) return null;
  const w = wAt(n.t, table.at);
  const head = headed(n, table);
  const right = figureColumns(
    table.rows.map((r) => r.cells.map(wordsOf)),
    head,
  );
  const rest = table.rows.slice(1).map((r) => JSON.stringify(r.height));
  const rows = [
    rowLike(n, first, head ? [] : right.map((a) => (a === null ? WORDS : FIGURE)), true),
    rowLike(
      n,
      second,
      right.map((a) => (a === null ? WORDS : FIGURE)),
      rest.every((h) => h === rest[0]),
    ),
  ].join("");
  const own = (name: "tblPr" | "tblGrid"): string => {
    const el = child(n, table.at, `w:${name}`);
    const kids = children(n, el).filter((x) => !["w:tblPrChange", "w:tblGridChange"].includes(n.name[x] ?? ""));
    return `<${w.el(name)}>${kids.map((x) => source(n, x)).join("")}</${w.el(name)}>`;
  };
  const root = tokenText(n.t, n.t.root).replace(/\s*\/?>$/u, ">");
  const close = /^<([^\s>]+)/u.exec(root)?.[1] ?? "";
  return `${root}<${w.el("body")}><${w.el("tbl")}>${own("tblPr")}${own("tblGrid")}${rows}</${w.el("tbl")}></${w.el("body")}></${close}>`;
}
