// The tables a Word file has, changed by their lines: rows, columns, joined cells and looks, in the file's own table.
import { expect, it } from "vitest";
import { para, run, tracked } from "../testing/word.ts";
import { cell, file, grid, p, saved, under, written } from "../testing/word-folder.ts";

const RIGHT = '<w:jc w:val="right"/>';
const BOLD = "<w:b/>";
const shade = (fill: string): string => `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`;
const LINES = '<w:tblW w:w="6000" w:type="dxa"/><w:tblBorders><w:top w:val="single" w:sz="4" w:color="000000"/><w:insideH w:val="single" w:sz="4" w:color="000000"/></w:tblBorders>';
const fees = file(
  p("Words."),
  grid(
    LINES,
    cell("Item", { look: BOLD }) + cell("Fee", { look: BOLD, props: RIGHT }),
    cell("Oak") + cell("12", { props: RIGHT }),
    cell("Ash", { tc: shade("FFF2CC") }) + cell("7", { props: RIGHT }),
    cell("Total", { look: BOLD }) + cell("19", { props: RIGHT, look: BOLD }),
  ),
  p("End."),
);
const rows = (lines: readonly string[]): string[] => lines.filter((l) => /^ *(?:\[[^\]]*\] )?\|/u.test(l));
const tableLines = (lines: readonly string[]): string[] => lines.filter((l) => l.includes("⟦table"));
/** Each row of the table with another cell typed at its end. */
const wider = (words: readonly string[]) => (all: string[]): string[] => {
  const more = [...words];
  return all.map((l) => (/^\{\w+\} \|/u.test(l) ? `${l} ${more.shift()} |` : l));
};

it("a new row looks as the row above it, and stands in its place", async () => {
  const s = await saved(fees, under("Oak", "| Yew | 40 |"));
  expect(rows(s.lines).slice(1, 4)).toEqual(["| Oak | [right-aligned] 12 |", "| Yew | [right-aligned] 40 |", "| [shaded FFF2CC] Ash | [right-aligned] 7 |"]);
});

it("a row typed plain under a bold total is plain, and one typed bold is bold", async () => {
  const s = await saved(fees, under("Total", "| VAT | 4 |", "| **All** | **23** |"));
  expect(rows(s.lines).slice(-2).map((l) => l.replace("[shaded FFF2CC] ", ""))).toEqual(["| VAT | [right-aligned] 4 |", "| **All** | [right-aligned] **23** |"]);
});

it("the last two rows are kept together where a row is added, and nowhere else", async () => {
  expect(tableLines((await saved(fees, under("Oak", "| Yew | 40 |"))).lines)[0]).toContain("last rows kept");
  for (const edit of [written(["Oak", "Elm"]), (all: string[]) => all.filter((l) => !l.includes("Oak")), written([/\[widths/u, "[no lines · widths"])]) {
    const { lines } = await saved(fees, edit);
    expect(tableLines(lines)[0]).not.toContain("kept");
  }
});

it("a sheet of labels, its rows of one exact height, gets no such keep with a row more", async () => {
  const label = '<w:trPr><w:trHeight w:val="2000" w:hRule="exact"/></w:trPr>';
  const s = await saved(file(p("Words."), grid(LINES, label + cell("Oak"), label + cell("Ash")), p("End.")), under("Ash", "[height 35.3 mm] | Elm |"));
  expect(rows(s.lines)).toEqual(["Oak", "Ash", "Elm"].map((x) => `[height 35.3 mm] | ${x} |`));
  expect(tableLines(s.lines)[0]).not.toContain("kept");
});

it("a column added takes the look of its rows, and the table stays as wide as it was", async () => {
  const s = await saved(fees, wider(["Year", "2027", "2028", "2029"]));
  expect(rows(s.lines)).toEqual([
    "| **Item** | [right-aligned] **Fee** | **Year** |",
    "| Oak | [right-aligned] 12 | 2027 |",
    "| [shaded FFF2CC] Ash | [right-aligned] 7 | 2028 |",
    "| **Total** | [right-aligned] **19** | **2029** |",
  ]);
  const widths = /widths ([\d.]+) pt, ([\d.]+) pt, ([\d.]+) pt/u.exec(tableLines(s.lines)[0] ?? "")?.slice(1).map(Number) ?? [];
  expect(widths.reduce((a, b) => a + b, 0)).toBeCloseTo(300, -1);
  // Under a header row, figures stand as the table's own column of figures does.
  const headed = file(grid(LINES, "<w:trPr><w:tblHeader/></w:trPr>" + cell("Item") + cell("Fee", { props: RIGHT }), cell("Oak") + cell("12", { props: RIGHT })), p("End."));
  expect(rows((await saved(headed, wider(["Paid", "4.50"]))).lines)).toEqual(["| Item | [right-aligned] Fee | [right-aligned] Paid |", "| Oak | [right-aligned] 12 | [right-aligned] 4.50 |"]);
});

it("rows and columns that come and go in one save leave the file's own table, with its lines", async () => {
  const s = await saved(fees, (all) => under("Oak", "| No | Yew | 40 |")(all.filter((l) => !l.includes("Ash")).map((l) => l.replace(/^(\{\w+\} \|) /u, "$1 No | "))));
  expect(rows(s.lines)).toEqual(["| **No** | **Item** | [right-aligned] **Fee** |", "| No | Oak | [right-aligned] 12 |", "| No | Yew | [right-aligned] 40 |", "| **No** | **Total** | [right-aligned] **19** |"]);
  expect(s.xml()).toContain('<w:insideH w:val="single" w:sz="4" w:color="000000"/>');
  expect(s.xml().match(/<w:tbl>/gu)).toHaveLength(1);
});

it("a column taken out goes from every row, and a cell joined over it narrows", async () => {
  const wide = file(grid(LINES, cell("A") + cell("B") + cell("C"), cell("Both", { tc: '<w:gridSpan w:val="2"/>' }) + cell("Z"), cell("a") + cell("b") + cell("c")), p("End."));
  const s = await saved(wide, written(["| A | B | C |", "| A | C |"], ["| Both | ⟨merged⟩ | Z |", "| Both | Z |"], ["| a | b | c |", "| a | c |"]));
  expect(rows(s.lines)).toEqual(["| A | C |", "| Both | Z |", "| a | c |"]);
  expect(s.xml()).not.toContain("gridSpan");
});

it("cells join over columns and down them, and part again with the words typed in them", async () => {
  const joined = await saved(fees, written([/(\| Oak \|).*/u, "$1 ⟨merged⟩ |"], [/(\| \*\*Total\*\* \|).*/u, "$1 ⟨merged above⟩ |"]));
  expect(rows(joined.lines)).toEqual(["| **Item** | [right-aligned] **Fee** |", "| Oak | ⟨merged⟩ |", "| [shaded FFF2CC] Ash | [right-aligned] 7 |", "| **Total** | ⟨merged above⟩ |"]);
  const parted = await saved(joined.file, written(["⟨merged⟩", "12"], ["⟨merged above⟩", "19"]));
  expect(rows(parted.lines).filter((l) => /Oak|Total/u.test(l)).map((l) => l.replace(/\[[^\]]*\] /gu, ""))).toEqual(["| Oak | 12 |", "| **Total** | 19 |"]);
});

it("a row in the midst of a cell merged down goes on with it", async () => {
  const merged = await saved(fees, written([/(\| \[shaded FFF2CC\] Ash \|).*/u, "$1 ⟨merged above⟩ |"]));
  const s = await saved(merged.file, under("Oak", "| Yew | ⟨merged above⟩ |"));
  expect(rows(s.lines).slice(1, 4)).toEqual(["| Oak | [right-aligned] 12 |", "| Yew | ⟨merged above⟩ |", "| [shaded FFF2CC] Ash | ⟨merged above⟩ |"]);
});

it("a row typed a cell short, or with a joined first cell, is refused with the row to write, which saves", async () => {
  for (const [what, was, now, code, instead] of [
    ["a cell short", /\| Oak \|.*/u, "| Oak |", "table_shape", "| Oak |  |"],
    ["with a joined first cell", /\| Oak \|/u, "| ⟨merged⟩ |", "not_expressible", "| Oak | [right-aligned] 12 |"],
  ] as const) {
    const s = await saved(fees, written([was, now], ["Ash", "Elm"]));
    const [not] = s.problems;
    expect([not?.code, not?.instead?.replace(/^\{\w+\} /u, "")], what).toEqual([code, instead]);
    expect((await saved(fees, written([/^\{\w+\} \| Oak.*/u, not?.instead ?? ""], ["Ash", "Elm"]))).problems, what).toEqual([]);
  }
});

it("a row or a table that is moved, or typed again in another order, is the one it was", async () => {
  const at = (all: readonly string[], words: string): number => all.findIndex((l) => l.includes(words));
  const swapped = ["| **Item** | [right-aligned] **Fee** |", "| [shaded FFF2CC] Ash | [right-aligned] 7 |", "| Oak | [right-aligned] 12 |", "| **Total** | [right-aligned] **19** |"];
  const byName = await saved(fees, (all) => all.toSpliced(at(all, "Oak"), 2, all[at(all, "Ash")] ?? "", all[at(all, "Oak")] ?? ""));
  const typed = await saved(fees, (all) => all.toSpliced(at(all, "Oak"), 2, "| Ash | 7 |", "| Oak | 12 |"));
  expect([rows(byName.lines), rows(typed.lines)]).toEqual([swapped, swapped]);
  const whole = await saved(fees, (all) => [all[0] ?? "", all[6] ?? "", ...all.slice(1, 6), all[7] ?? ""]);
  expect(whole.lines.slice(0, 2)).toEqual(["Words.", "End."]);
  expect(rows(whole.lines)).toHaveLength(4);
  expect(whole.xml()).toContain('<w:insideH w:val="single" w:sz="4" w:color="000000"/>');
});

it("a table stays while its rows do, and goes with its rows, whether its own line is there or not", async () => {
  const s = await saved(fees, (all) => all.filter((l) => !l.includes("⟦table")));
  expect(rows(s.lines)).toHaveLength(4);
  expect(s.notes).toEqual(["table_line_back"]);
  for (const gone of [/\} \|/u, /\} \||⟦table/u]) expect((await saved(fees, (all) => all.filter((l) => !gone.test(l)))).lines).toEqual(["Words.", "End."]);
});

it("a line typed between two rows parts the table, and the line between two tables taken out joins them", async () => {
  const s = await saved(fees, under("Oak", "Between."));
  expect(s.lines.map((l) => (l.includes("⟦table") ? "table" : l.startsWith("|") ? "row" : l))).toEqual(["Words.", "table", "row", "row", "Between.", "table", "row", "row", "End."]);
  const second = (await saved(s.file, (all) => all.filter((l, k) => !l.includes("Between.") && !(l.includes("⟦table") && k > 3)))).lines;
  expect(tableLines(second)).toHaveLength(1);
  expect(rows(second)).toHaveLength(4);
});

it("the look words of a table's line are set and taken off, and a word that is a cell's is refused", async () => {
  const s = await saved(fees, written([/\[widths[^\]]*\]/u, "[widths 100 pt, 200 pt · no lines · header row · rows not split · gutter 12 pt · fixed columns · width 80%]"]));
  const [line] = tableLines(s.lines);
  for (const word of ["no lines", "header row", "rows not split", "gutter 12 pt", "fixed columns", "width 80%"]) expect(line).toContain(word);
  expect(s.xml()).not.toMatch(/<w:insideH w:val="single"/u);
  const [bare] = tableLines((await saved(s.file, written([/\[[^\]]*\] (?=⟦table)/u, ""], [" · header row", ""]))).lines);
  for (const word of ["rows not split", "gutter", "fixed columns", "width 80%", "no lines"]) expect(bare).not.toContain(word);
  expect((await saved(fees, written([/\[(widths[^\]]*)\]/u, "[$1 · header shaded D9E2F3]"]))).problems.map((x) => x.reason?.code)).toEqual(["style_not_found"]);
});

it("a row's height is set, exactly or at least, and goes with its word, and rows N sets every row", async () => {
  const s = await saved(fees, written([/(\{\w+\}) \| Oak/u, "$1 [height 20 mm] | Oak"], [/(\{\w+\}) \| (\[shaded FFF2CC\]) Ash/u, "$1 [height at least 30 pt] | $2 Ash"]));
  expect(rows(s.lines).map((l) => /^\[height[^\]]*\]/u.exec(l)?.[0])).toEqual([undefined, "[height 20 mm]", "[height at least 10.6 mm]", undefined]);
  expect(s.xml()).toMatch(/<w:trHeight (?=[^>]*w:val="1134")(?=[^>]*w:hRule="exact")/u);
  expect(rows((await saved(s.file, written([/\[height 20 mm\] /u, ""]))).lines)[1]).toBe("| Oak | [right-aligned] 12 |");
  expect(rows((await saved(fees, written([/\[widths/u, "[rows 1 cm · widths"]))).lines).every((l) => l.startsWith("[height 10 mm]"))).toBe(true);
  expect((await saved(fees, written([/(\{\w+\}) \| Oak/u, "$1 [height 20] | Oak"]))).outcome).toBe("refused");
});

const state = (words: string, fill: string): string => cell(words, { tc: shade(fill) });
const states = file(p("Words."), grid(LINES, cell("Work") + cell("State"), cell("Dig") + state("Open", "C6EFCE"), cell("Cut") + state("Late", "FFC7CE"), cell("Sow") + state("Open", "C6EFCE"), cell("Mow") + state("Late", "FFC7CE")), p("End."));
it("where a table's colours go with its words a cell takes the colour and the look of the word typed in it, and a new row too", async () => {
  const s = await saved(states, (all) => under("Mow", "| Rake | Open |", "| Prune | Lost |")(written(["Dig | [shaded C6EFCE] Open", "Dig | [shaded C6EFCE] Late"])(all)));
  expect(rows(s.lines).map((l) => /\[shaded (\w+)\] \w+/u.exec(l)?.[0])).toEqual([undefined, "[shaded FFC7CE] Late", "[shaded FFC7CE] Late", "[shaded C6EFCE] Open", "[shaded FFC7CE] Late", "[shaded C6EFCE] Open", undefined]);
  const LATE = "[shaded C0392B] [**Late**]{colour FFFFFF}";
  const late = cell("Late", { tc: shade("C0392B"), look: `${BOLD}<w:color w:val="FFFFFF"/>` });
  const white = file(grid(LINES, cell("Work") + cell("State"), cell("Dig") + state("Open", "C6EFCE"), cell("Cut") + late, cell("Sow") + state("Open", "C6EFCE"), cell("Mow") + late), p("End."));
  const over = await saved(white, written(["Dig | [shaded C6EFCE] Open", "Dig | [shaded C6EFCE] Late"], [`Cut | ${LATE}`, `Cut | ${LATE.replace("Late", "Open")}`]));
  expect(rows(over.lines).slice(1, 3)).toEqual([`| Dig | ${LATE} |`, "| Cut | [shaded C6EFCE] Open |"]);
  const again = await saved(white, (all) => under("Sow", "| Cut | Late |")(all.filter((l) => !l.includes("| Cut |"))));
  expect(rows(again.lines).slice(2, 4)).toEqual(["| Sow | [shaded C6EFCE] Open |", `| Cut | ${LATE} |`]);
  const striped = file(grid(LINES, cell("A", { tc: shade("DDDDDD") }), cell("B"), cell("C", { tc: shade("DDDDDD") }), cell("D")), p("End."));
  expect(rows((await saved(striped, written(["| B |", "| A |"]))).lines)[1]).toBe("| A |");
});

it("a table in a cell is lines under its row, whose words, rows and cells are its own", async () => {
  const inner = grid(LINES, cell("Seed") + cell("5"), cell("Bulb") + cell("6"));
  const nested = file(p("Words."), grid(LINES, cell("Outer") + `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${inner}${p("Under it.")}</w:tc>`, cell("Next") + cell("row")), p("End."));
  const s = await saved(nested, (all) => under("Bulb", "    | Corm | 7 |")(written(["Seed | 5", "Seed | 50"])(all)));
  expect(rows(s.lines)).toEqual(["| Outer | ⟦table⟧ ¶ Under it. |", "    | Seed | 50 |", "    | Bulb | 6 |", "    | Corm | 7 |", "| Next | row |"]);
  expect((await saved(nested, under("End.", "More."))).xml()).toContain(inner);
  const anew = await saved(nested, (all) => all.map((l) => l.replace(/\{\w+\} /u, "").replace("Words.", "Other words.")));
  expect([anew.lines[0], anew.xml().includes(inner)]).toEqual(["Other words.", true]);
  expect(rows((await saved(nested, under("Bulb", "| Last | one |"))).lines).slice(3)).toEqual(["| Last | one |", "| Next | row |"]);
});

it("the file's row with another person's pending change in it stays theirs, and holds back no other row", async () => {
  const pending = file(p("Words."), grid(LINES, cell("Oak") + cell("12"), `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(run("Ash ") + tracked("ins", 9, "tree"))}</w:tc>${cell("7")}`), p("End."));
  const s = await saved(pending, written(["| Oak |", "| [shaded FFF2CC] Oak |"], ["Ash tree", "Ash bush"]));
  expect(rows(s.lines)[0]).toBe("| [shaded FFF2CC] Oak | 12 |");
  expect(s.xml()).toContain('w:author="Tove Berg"');
});

it("a new row goes behind one whose text is longer than a line of the folder", async () => {
  const s = await saved(file(p("Terms"), grid("", cell("Packing") + cell("The goods are packed in wood and marked with the order. ".repeat(40)), cell("Freight") + cell("Paid by the buyer.")), p("End.")), (all) => all.flatMap((l) => (l.includes("Freight") ? ["| Insurance | None. |", l] : [l])));
  expect(rows(s.lines).map((l) => l.split(" ")[1])).toEqual(["Packing", "Insurance", "Freight"]);
});

it("columns put in and taken out at several places in one save leave the cells between as they were", async () => {
  const FILL = shade("EAF1DD");
  const stalls = file(p("Stalls."), grid("", ...[["Day", "Stall", "Hours"], ["Friday", "Bakery", "8 to 12"], ["Sunday", "Flowers", "9 to 1"]].map((r) => r.map((c) => cell(c, { tc: FILL })).join(""))), p("End."));
  const cellsBy = (to: (cells: string[]) => readonly string[]) => (all: string[]): string[] =>
    all.map((l) => ((m) => (m === null ? l : `${m[1]}| ${to((m[2] ?? "").split(" | ")).join(" | ")} |`))(/^(\{\w+\} )\| (.*) \|$/u.exec(l)));
  const words = (lines: readonly string[]): string[] => rows(lines).map((l) => l.replaceAll("[shaded EAF1DD] ", ""));
  for (const tracked of [false, true]) {
    const more = await saved(stalls, cellsBy((cs) => cs.flatMap((c, k) => [c, `x${k}`])), { tracked });
    expect(words(more.lines)).toEqual(["| Day | x0 | Stall | x1 | Hours | x2 |", "| Friday | x0 | Bakery | x1 | 8 to 12 | x2 |", "| Sunday | x0 | Flowers | x1 | 9 to 1 | x2 |"]);
    expect(more.xml().split("<w:cellIns ").length - 1).toBe(tracked ? 9 : 0);
    const less = await saved(stalls, cellsBy(([, stall = ""]) => [stall.replace("Flowers", "Bulbs")]), { tracked });
    expect(words(less.lines)).toEqual(["| Stall |", "| Bakery |", "| Bulbs |"]);
    expect(less.xml().split("<w:cellDel ").length - 1).toBe(tracked ? 6 : 0);
    expect((less.xml().match(/<w:tc>.*?<\/w:tc>/gsu) ?? []).filter((x) => x.includes("EAF1DD"))).toHaveLength(tracked ? 9 : 3);
  }
});

it("a table whose other cells are written anew beside a column taken out is made again, a cell's second paragraph kept, and told so", async () => {
  const two = cell("Small lamp").replace("</w:p>", `</w:p>${p("Of the hall.")}`);
  const store = file(p("Before."), grid("", cell("Item") + cell("Size") + cell("Cost"), cell("Lamp") + two + cell("12 marks")), p("After."));
  const s = await saved(store, (all) => all.map((l) => l.replace("| Item | Size | Cost |", "| Kind | Price |").replace("| Lamp | Small lamp", "| Oil").replace("12 marks", "Free")));
  expect([rows(s.lines), s.lines.at(0), s.lines.at(-1)]).toEqual([["| Kind | Price |", "| Oil ¶ Of the hall. | Free |"], "Before.", "After."]);
  expect(s.told).toContain("saved as a new table");
});

it("a look written inside ⟦table · …⟧ is refused with the line that says it in its [ ], which is taken", async () => {
  const s = await saved(fees, (all) => all.map((l) => l.replace("] ⟦table · 4 rows × 2 columns", " · no header row] ⟦table · 4 rows × 2 columns · Normal Table")));
  const instead = s.problems[0]?.instead ?? "";
  expect([s.problems.length, instead.replace(/^\{\w+\} /u, "")]).toEqual([1, expect.stringMatching(/^\[.* · no header row · Normal Table\] ⟦table · 4 rows × 2 columns/u)]);
  const again = await saved(fees, (all) => all.map((l) => (l.includes("⟦table") ? instead : l)));
  expect([again.problems, again.xml().includes('<w:tblStyle w:val="TableNormal"/>')]).toEqual([[], true]);
});
