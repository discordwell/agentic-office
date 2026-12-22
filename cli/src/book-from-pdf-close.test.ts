// ao new <file.xlsx> --from <file.pdf>: tables whose rows and columns stand close, in PDFs with no tags and few rules:
// cells that wrap in more than one column, a heading row that looks like the rows under it, a row the page's end cuts,
// a paragraph right over a table, and tables on pages whose text is set in columns. Drawn by hand.
import { existsSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { sheetsShown, type ShownSheet } from "./testing/shown-cells.ts";

const MS = 120_000;
afterEach(removeCopies);

/** A row's cells, each its lines as the page wraps them. */
type Cells = readonly (readonly string[])[];

/** Rows of wrapped cells from `top` down, 12 pt between a cell's lines and `apart` more between rows, each cell at its row's top or middle. */
function wrapped(xs: readonly number[], top: number, rows: readonly Cells[], face: string, middle = true, apart = 6): string[] {
  let y = top;
  return rows.flatMap((r) => {
    const most = Math.max(...r.map((c) => c.length));
    const at = y;
    y += 12 * most + apart;
    return r.flatMap((c, j) => c.map((t, i) => words(xs[j] ?? 0, at + (middle ? 6 * (most - c.length) : 0) + 12 * i, t, face)));
  });
}

async function made(pages: readonly (readonly string[])[]): Promise<{ text: string; exit: number; sheets: ShownSheet[] }> {
  const source = written("slipway.pdf", drawnPdf(pages));
  const file = source.replace(/pdf$/u, "xlsx");
  const out = await runAo(["new", file, "--from", source], { PATH: "" });
  return { ...out, sheets: existsSync(file) ? sheetsShown(file) : [] };
}

const XS = [72, 170, 320, 400];
const HEAD: Cells = [["Part"], ["What was done"], ["Cost"], ["Seen by"]];
const REPAIRS: readonly Cells[] = [
  [["Winch drum and", "its brake"], ["Taken down, cleaned and", "greased, then put back with", "two new pins"], ["212.40"], ["Bosun and", "deckhand"]],
  [["Fender"], ["Sewn where it had split", "along the seam"], ["18.00"], ["Bosun"]],
  [["Shackles, the set", "by the jetty"], ["Counted; three were bent", "and have gone"], ["41.75"], ["Deckhand"]],
  [["Tarpaulin"], ["Dried, folded and hung up", "over the thwarts of the", "old dinghy"], ["0.00"], ["Bosun and", "deckhand"]],
];
const textOf = (r: Cells): string[] => r.map((c) => c.join(" "));

describe("rows whose cells wrap, with no rules between them", () => {
  it.each([["middle", true], ["top", false]] as const)("are a row each, their cells set at its %s", async (_at, middle) => {
    const m = await made([[...wrapped(XS, 100, [HEAD], "B 10"), ...wrapped(XS, 120, REPAIRS, "F 10", middle)]]);
    expect(m.exit, m.text).toBe(0);
    expect(m.sheets[0]?.rows).toEqual([HEAD, ...REPAIRS].map(textOf));
    expect(m.text).not.toContain("Not sure");
  }, MS);
});

describe("a table that goes on over the page", () => {
  const rows = (from: number, n: number): string[][] => Array.from({ length: n }, (_, k) => [`K-${from + k}`, `${(from + k) % 28 + 1} May 2031`, `${40 + 3 * (from + k)}`]);
  const COLS = [72, 130, 220];
  const drawn = (top: number, of: readonly (readonly string[])[]): string[] => of.flatMap((r, k) => r.flatMap((t, j) => (t === "" ? [] : [words(COLS[j] ?? 0, top + 18 * k, t)])));

  it("leaves out its first row said again there, though it looks like every other row", async () => {
    const head = ["Berth", "Laid up", "Launched"];
    const berths = Array.from({ length: 12 }, (_, k) => [`Jetty ${"abcdefghijkl"[k]}`, k % 2 === 0 ? "in autumn" : "in winter", k % 3 === 0 ? "by crane" : "by slipway"]);
    const m = await made([drawn(500, [head, ...berths.slice(0, 6)]), drawn(72, [head, ...berths.slice(6)])]);
    expect(m.exit, m.text).toBe(0);
    expect(m.sheets.map((s) => s.rows)).toEqual([[head, ...berths]]);
  }, MS);

  it("reads the row the page's end cuts as one", async () => {
    const [first, second] = [rows(1, 6), rows(8, 6)];
    const cut = [["K-", "7 May", "61"], ["7", "2031", ""]];
    const m = await made([drawn(500, [["Tag", "Tested", "Load"], ...first, cut[0] ?? []]), drawn(72, [cut[1] ?? [], ...second])]);
    expect(m.exit, m.text).toBe(0);
    expect(m.sheets[0]?.rows).toEqual([["Tag", "Tested", "Load"], ...first, ["K-7", "7 May 2031", "61"], ...second]);
    expect(m.text).not.toContain("Not sure");
  }, MS);
});

describe("where a table ends", () => {
  it("has the last lines of its last row's cell, on the page it goes on to", async () => {
    const all = Array.from({ length: 4 }, () => REPAIRS).flat();
    const [first, rest] = [all.slice(0, 9), all.slice(9, 13)];
    const m = await made([
      [...wrapped(XS, 330, [HEAD], "B 10"), ...wrapped(XS, 350, first, "F 10", false)],
      [...wrapped(XS, 72, rest, "F 10", false), words(72, 330, "The next round is in the spring, once the boats that were on the slipway are back in the water.")],
    ]);
    expect(m.exit, m.text).toBe(0);
    expect(m.sheets.map((s) => s.rows)).toEqual([[HEAD, ...first, ...rest].map(textOf)]);
  }, MS);

  it("is where another with columns of its own starts, further under it than its rows stand apart", async () => {
    const [one, two] = [
      [["Berth", "Winch", "Fenders"], ["Jetty east", "hand", "4"], ["Jetty west", "electric", "6"], ["Slipway", "none", "2"]],
      [["Paid by", "Winter", "Summer", "Both"], ["Bosun", "12.00", "18.50", "30.50"], ["Deckhand", "9.25", "11.00", "20.25"], ["Visitor", "31.00", "44.00", "75.00"]],
    ];
    const set = (xs: readonly number[], top: number, rows: readonly (readonly string[])[]): string[] => rows.flatMap((r, k) => r.map((t, j) => words(xs[j] ?? 0, top + 16 * k, t, k === 0 ? "B 10" : "F 10")));
    const m = await made([[...set([72, 210, 380], 100, one), ...set([72, 170, 290, 450], 176, two)]]);
    expect(m.exit, m.text).toBe(0);
    expect(m.sheets.map((s) => s.rows)).toEqual([one, two]);
  }, MS);
});

describe("words beside or over a table", () => {
  const PRICES = [["Item", "2030", "2031"], ["Paddle, ash", "44.10", "46.00"], ["Rowlock, pair", "17.25", "18.50"], ["Kedge, 8 kg", "96.00", "99.90"]];
  const prices = (x: number, top: number): string[] => PRICES.flatMap((r, k) => r.map((t, j) => words(x + (j === 0 ? 0 : 40 + 60 * j), top + 14 * k, t, k === 0 ? "B 10" : "F 10")));

  it("leaves a paragraph's last line out of the table right under it, whatever figures it ends with", async () => {
    const m = await made([
      [
        words(72, 100, "The prices below are those the chandler gave us at the door on the day, and hold until the end of"),
        words(72, 113, "June, less 5.00 on orders over 250.00."),
        ...prices(72, 128),
      ],
    ]);
    expect(m.exit, m.text).toBe(0);
    expect(m.sheets.map((s) => s.rows)).toEqual([PRICES]);
  }, MS);

  it("reads a table whole that stands across a page whose text is set in two columns", async () => {
    const [left, right] = [
      ["The slipway was closed for nine days", "while the winch was off its bed, and", "the boats that were due out waited at", "the jetty with their covers on, since", "there was no room for them ashore.", "Nobody was charged for the wait, and", "the harbour let us use its crane."],
      ["When the winch came back we ran it", "empty for a morning before we hung a", "weight on it, and wrote down how far", "the brake let it slip each time. It", "held better than it had in years, and", "the first boat went down that evening", "with the whole yard looking on."],
    ];
    const text = (down: number): string[] => [...left, ...right].map((t, k) => words(k < 7 ? 72 : 320, down + 13 * (k % 7) + (k < 7 ? 0 : 5), t));
    const wide = PRICES.flatMap((r, k) => r.map((t, j) => words([72, 280, 460][j] ?? 0, 240 + 14 * k, t, k === 0 ? "B 10" : "F 10")));
    const m = await made([[...text(100), ...wide, ...text(330)]]);
    expect(m.exit, m.text).toBe(0);
    expect(m.sheets.map((s) => s.rows)).toEqual([PRICES]);
  }, MS);
});
