// A table under review: another person's joins and rows, a table's own changes in Word's form, and what a save may take
// out of a table with joined cells or a table in a cell. What is refused leaves the table whole.
import { describe, expect, it } from "vitest";
import { each } from "../testing/each.ts";
import { cell, file, grid, p, saved, under, written } from "../testing/word-folder.ts";
import { marks, reviewed, turned, whole, words } from "../testing/word-marks.ts";
import { commented, para, partOf, run, tracked, word } from "../testing/word.ts";

const BERG = 'w:author="Tove Berg" w:date="2027-03-01T09:00:00Z"';
const JOIN = (id: number, how: "rest" | "cont"): string => `<w:cellMerge w:id="${id}" ${BERG} w:vMerge="${how}"/>`;
const DOWN = { tc: '<w:vMerge w:val="restart"/>' };
const ON = { tc: "<w:vMerge/>" };
/** Rows of the first column joined down by Tove Berg, the join pending. */
const joining = (...of: readonly string[]): Uint8Array => file(p("Halls."), grid("", ...of.map((t, k) => cell(t, { tc: JOIN(80 + k, k === 0 ? "rest" : "cont") }) + cell(`Row ${k + 1}`))), p("End."));
const lines = async (f: Uint8Array): Promise<string[]> => (await words(f)).filter((l) => /^\s*\|/u.test(l));

describe("a pending join of cells", () => {
  it("accepted for a cell, a row or the table is written there alone", () =>
    each([
      ["of two, the lower one's words go up", ["Hall", "Yard"], "Hall ¶ Yard"],
      ["of three, in their order, and an empty one gives no line", ["Hall", "", "Yard"], "Hall ¶ Yard"],
      ["under an empty one, which keeps no empty line above them", ["", "Yard"], "Yard"],
    ], async (_, of, now) => {
      for (const as of [{}, { tracked: true }]) {
        const s = await saved(joining(...of), turned("accept"), as);
        expect((await lines(s.file)).map((l) => l.split(" | ")[0])).toEqual([`| ${now}`, ...of.slice(1).map(() => "| ⟨merged above⟩")]);
        expect(marks(partOf(s.file))).toEqual([]);
      }
    }));
  it("refused leaves both cells and their words, and is accepted beside a word typed in the same save", async () => {
    const s = await saved(joining("Hall", "Yard"), turned("reject"));
    expect(await lines(s.file)).toEqual(["| Hall | Row 1 |", "| Yard | Row 2 |"]);
    const t = await saved(joining("Hall", "Yard"), (l) => written(["Row 1", "Row one"])([...turned("accept")(l)]));
    expect((await lines(t.file))[0]).toBe("| Hall ¶ Yard | Row one |");
  });
});

describe("a row beside pending changes", () => {
  const theirs = (row: string): string => {
    let id = 60;
    return `<w:trPr><w:ins w:id="60" ${BERG}/></w:trPr>${row.replace(/<w:r><w:t[^>]*>([^<]*)<\/w:t><\/w:r>/gu, (_, t: string) => tracked("ins", ++id, t))}`;
  };
  const f = (): Uint8Array => file(p("Halls."), grid("", cell("Hall") + cell("Dry"), theirs(cell("Loft") + cell("Cold")), cell("Yard") + cell("Wet")), p("End."));
  it("is written under and over a reviewer's new row, which stays theirs", async () => {
    for (const as of [{}, { tracked: true }]) {
      const s = await saved(f(), (l) => under("| Hall |", "| Attic | Warm |")(under("| Loft |", "| Cellar | Cool |")(l)), as);
      expect((await lines(s.file)).map((l) => l.split(" | ")[0])).toEqual(["| Hall", "| Attic", "| Loft", "| Cellar", "| Yard"]);
      expect(partOf(s.file)).toContain(`<w:trPr><w:ins w:id="60" ${BERG}/></w:trPr>`);
    }
  });
  it("of theirs taken out in a tracked save is gone, and still theirs where that is rejected", async () => {
    const r = await reviewed(f(), (l) => l.filter((x) => !x.includes("Loft") && !/rev|Cold/u.test(x)));
    expect([(await lines(r.accepted.file)).length, (await lines(r.rejected.file)).length, partOf(r.rejected.file).includes('w:id="60"')]).toEqual([2, 3, true]);
  });
});

describe("a tracked change of a table's own properties", () => {
  const t = (more = ""): Uint8Array => file(p("Halls."), grid('<w:tblW w:w="6000" w:type="dxa"/><w:jc w:val="left"/>', cell("Hall") + cell("Dry"), cell("Yard", { tc: more }) + cell("Wet")), p("End."));
  const wide = written(["[widths 150 pt, 150 pt", "[fixed columns · widths 150 pt, 150 pt"]);
  it("is one change in Word's whole form, the properties before in it, and its rejection gives them back", async () => {
    const r = await reviewed(t(), wide);
    expect(marks(partOf(r.pending.file))).toContain("tblPrChange");
    expect(/<w:tblPrChange [^>]*>.*?<\/w:tblPrChange>/su.exec(partOf(r.pending.file))?.[0]).toContain('<w:tblW w:w="6000" w:type="dxa"/>');
    expect(r.pending.lines.filter((l) => l.includes("↳"))).toHaveLength(1);
    expect(whole(partOf(r.rejected.file))).toBe(whole(partOf(t())));
  });
  it("leaves another person's pending change of a cell as it was, and is refused on that cell", async () => {
    const change = `<w:tcPrChange w:id="77" ${BERG}><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr></w:tcPrChange>`;
    expect(partOf((await saved(t(change), wide, { tracked: true })).file)).toContain(change);
    const s = await saved(t(change), written(["| Yard", "| [shaded FFEE00] Yard"]), { tracked: true });
    expect([s.outcome, s.told.includes("by Tove Berg, which stays theirs")]).toEqual(["refused", true]);
  });
  it("is kept whole by a direct save over it, whose rejection gives the table before the first", async () => {
    const first = await saved(t(), wide, { tracked: true });
    const s = await saved(first.file, written(["fixed columns", "fixed columns · no lines"]));
    const back = await saved(s.file, turned("reject"));
    expect([partOf(s.file).match(/<w:tblPrChange/gu)?.length, /<w:jc w:val="(\w+)"/u.exec(partOf(back.file))?.[1]]).toEqual([1, "left"]);
  });
});

describe("a table with joined cells or a table in a cell", () => {
  const joined = (): Uint8Array => file(p("Halls."), grid("", cell("Hall", DOWN) + cell("Dry"), cell("", ON) + cell("Wet"), cell("Loft") + cell("Cold")), p("End."));
  const inner = cell("x").replace(para(run("x")), grid("", cell("In") + cell("ner"), cell("Low") + cell("er")) + p("under"));
  const nested = (): Uint8Array => file(p("Halls."), grid("", cell("Hall") + inner, cell("Loft") + cell("Cold")), p("End."));
  it("loses the row where a join starts with the join whole above and below, tracked with both answers", async () => {
    const two = (): Uint8Array => file(p("Halls."), grid("", cell("Hall", DOWN) + cell("Dry"), cell("", ON) + cell("Wet"), cell("Loft", DOWN) + cell("Cold"), cell("", ON) + cell("Warm")), p("End."));
    const without = (l: string[]) => l.filter((x) => !x.includes("| Loft |"));
    const now = await lines((await saved(two(), without)).file);
    expect(now.slice(0, 2)).toEqual(["| Hall | Dry |", "| ⟨merged above⟩ | Wet |"]);
    expect(now[2]).not.toContain("merged above");
    const r = await reviewed(two(), without);
    expect([await lines(r.accepted.file), await lines(r.rejected.file)]).toEqual([now, await lines(two())]);
  });
  it("is refused in a form it cannot take, and stays whole", () =>
    each([
      ["the table in it taken out of its row, its lines kept", (l: string[]) => written(["⟦table⟧ ¶ ", ""])(l)],
      ["its lines taken out, the table kept in its row", (l: string[]) => l.filter((x) => !/^\{\w+\} {4}/u.test(x))],
      ["its row taken out, its lines kept", (l: string[]) => l.filter((x) => !x.includes("| Hall |"))],
      ["a fourth cell in a row of it", (l: string[]) => written(["| In | ner |", "| In | ner | more |"])(l)],
      ["a table typed in a cell with its rows under it", (l: string[]) => under("| Loft |", "    | a | b |")(written(["Cold", "⟦table⟧"])(l))],
    ], async (_, typed) => {
      const s = await saved(nested(), typed);
      expect([s.outcome === "applied", s.problems.length > 0 || /not written/iu.test(s.told)]).toEqual([false, true]);
    }));
  it("in a cell goes with all its lines, or with the row that holds it", async () => {
    const gone = (row: boolean) => (l: string[]) => l.filter((x) => !/^\{\w+\} {4}/u.test(x) && !(row && x.includes("| Hall |"))).map((x) => x.replace("⟦table⟧ ¶ ", ""));
    for (const as of [{}, { tracked: true }]) {
      const s = await saved(nested(), gone(false), as);
      const now = as.tracked === undefined ? s : await saved(s.file, turned("accept"));
      expect([partOf(now.file).match(/<w:tbl>/gu)?.length, (await lines(now.file))[0]]).toEqual([1, expect.stringMatching(/^\| Hall \| (?:\{\w+\} )?under \|$/u)]);
    }
    expect(await lines((await saved(nested(), gone(true))).file)).toEqual(["| Loft | Cold |"]);
  });
  it("keeps its join past a row that is refused, and the save's other rows are written", async () => {
    const s = await saved(joined(), (l) => written(["| Loft | Cold |", "| Loft | Cold | more |"], ["Dry", "Damp"])(l));
    expect([await lines(s.file ?? joined()), s.told.includes("| Loft | Cold |")]).toEqual([[expect.stringMatching(/^\| Hall \| D/u), "| ⟨merged above⟩ | Wet |", "| Loft | Cold |"], true]);
  });
});

describe("a table taken out or made again", () => {
  it("at the end of the text leaves a paragraph there, and tracked, goes and comes back", async () => {
    const f = file(p("Halls."), grid("", cell("Hall")), p(""));
    const without = (l: string[]) => l.filter((x) => !/table|\| Hall|^\{\w+\} ?$/u.test(x));
    expect(partOf((await saved(f, without)).file)).toMatch(/<\/w:p><w:sectPr/u);
    const r = await reviewed(f, without);
    expect([partOf(r.accepted.file).includes("<w:tbl>"), await lines(r.rejected.file)]).toEqual([false, ["| Hall |"]]);
  });
  it("with a comment in a cell keeps it on the struck words where tracked, and names it where it went", async () => {
    const f = (): Uint8Array => word(p("Halls.") + grid("", cell("x").replace(run("x"), commented(3, run("Hall"))) + cell("Dry")) + p("End."), { comments: { 3: "Which one?" } });
    const anew = (l: string[]) => l.flatMap((x) => (/^\{\w+\} .*⟦table/u.test(x) ? ["", "| Yard | Wet | Long |", ""] : x.includes("| Hall") || x.includes("↳") ? [] : [x]));
    const s = await saved(f(), anew);
    expect([partOf(s.file).includes("commentReference"), /Which one\?|comment/u.test(s.told)]).toEqual([false, true]);
    expect(partOf((await saved(f(), anew, { tracked: true })).file)).toContain("commentReference");
  });
  it("cleared cell by cell, tracked, leaves one empty paragraph once accepted, or the new words alone", async () => {
    const two = cell("x").replace(para(run("x")), p("Dry") + p("Swept"));
    const f = (): Uint8Array => file(p("Halls."), grid("", cell("Hall") + two), p("End."));
    const after = async (now: string) => lines((await reviewed(f(), written([/Dry ¶ (?:\{\w+\} )?Swept/u, now]))).accepted.file);
    expect([await after(""), await after("Wet")]).toEqual([["| Hall |  |"], ["| Hall | Wet |"]]);
  });
  it("new in a tracked save has every paragraph mark inserted once, but the last of a cell of several, which Word keeps", async () => {
    const s = await saved(file(p("Halls."), p("End.")), under("Halls.", "", "| Hall | Dry ¶ Swept ¶ Locked |", ""), { tracked: true });
    const xml = partOf(s.file);
    const inTable = xml.slice(xml.indexOf("<w:tbl>"), xml.indexOf("</w:tbl>"));
    expect([inTable.match(/<w:p>/gu)?.length, inTable.match(/<w:rPr><w:ins [^>]*\/>/gu)?.length]).toEqual([4, 3]);
  });
});
