// Faults that once harmed a Word file of somebody's, each with the one test that keeps it away.
import { expect, it } from "vitest";
import { change, join } from "../index.ts";
import { BY, changed, compared, decided, linesOf, named, refused, said, texts } from "../testing/calls.ts";
import { HEADING, para, partOf, picture, run, word } from "../testing/word.ts";
import { cell, file, grid, itemOf, p, saved, under } from "../testing/word-folder.ts";

it("a new line under the last line of a memo's head looks as the memo's text does and not as the head, whose words hang beside a label", async () => {
  const head = (label: string, words: string): string => para(`${run(label)}<w:r><w:tab/></w:r>${run(words)}`, { props: '<w:tabs><w:tab w:val="left" w:pos="1440"/></w:tabs><w:ind w:left="1440" w:hanging="1440"/>' });
  const memo = [head("To:", "All wardens"), head("Subject:", "Berths closed in June")];
  const [text, NEW] = ['<w:spacing w:line="276" w:lineRule="auto"/><w:jc w:val="both"/>', "Please move your boat by noon."];
  for (const [body, look] of [[[], ""], [[p("Berths 4 to 9 close on 1 June.", text)], text], [[p("Berths 4 to 9 close on 1 June.")], ""]] as const) {
    const xml = (await saved(file(...memo, ...body), under("Subject:", NEW))).xml();
    const made = xml.match(/<w:p>.*?<\/w:p>/gu)?.find((x) => x.includes(NEW)) ?? "";
    expect(/<w:pPr>(.*?)<\/w:pPr>/u.exec(made)?.[1] ?? "").toBe(look);
  }
});

it("a new item of a list has the font, the colour and the size that the words of its neighbours have by hand", async () => {
  const FACE = '<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/><w:color w:val="1F3864"/><w:sz w:val="18"/>';
  const item = (text: string): string => para(run(text).replace("<w:r>", `<w:r><w:rPr>${FACE}</w:rPr>`), { props: itemOf(1) });
  for (const tracked of [false, true]) {
    const s = await saved(file(item("Oars are dried."), item("Keys are kept."), p("The end.")), under("Oars", "- The ropes hang here."), { tracked });
    expect(s.xml()).toContain(`<w:r><w:rPr>${FACE}</w:rPr><w:t xml:space="preserve">The ropes hang here.`);
  }
});

const RIGHT = { props: '<w:jc w:val="right"/>' };
const joined = (text: string, span: number): string => cell(text, { tc: `<w:gridSpan w:val="${span}"/>` });
const TABLES = {
  "joined cells before one with a look": grid("", cell("Berth") + cell("Boat") + cell("Keeper") + cell("Dues", RIGHT), cell("North") + joined("Skiff", 2) + cell("140", RIGHT), joined("Total", 3) + cell("140", RIGHT)),
  "a column left out at the end of a row": grid("", cell("Berth") + cell("Boat") + cell("Dues"), `<w:trPr><w:gridAfter w:val="1"/></w:trPr>${cell("North")}${cell("Skiff")}`),
  "a column left out at its start": grid("", cell("Berth") + cell("Boat") + cell("Dues"), `<w:trPr><w:gridBefore w:val="1"/></w:trPr>${cell("Skiff")}${cell("140", RIGHT)}`),
};

it("a row copied from what read gives goes in again as a new row, whatever cells it joins or leaves out", async () => {
  for (const table of Object.values(TABLES)) {
    const was = file(p("Berths"), table, p("End."));
    const lines = await texts(was);
    const shape = (made: Uint8Array, at: number): string[] => (partOf(made).match(/<w:tr>.*?<\/w:tr>/gu)?.[at] ?? "").match(/<w:grid(?:Span|Before|After) [^>]*>|<w:jc [^>]*>/gu) ?? [];
    for (const [k, row] of (await linesOf(was)).filter((l) => l.text.startsWith("|")).entries()) {
      const now = await changed(was, [{ after: row.line, text: row.text }]);
      expect((await texts(now.file)).slice(2)).toEqual(lines.toSpliced(lines.indexOf(row.text) + 1, 0, row.text).slice(2));
      expect(shape(now.file, k + 1)).toEqual(shape(was, k));
    }
  }
});

it("a new row of a width that no row of its table has is refused with the width that works", async () => {
  const was = file(p("Berths"), TABLES["a column left out at the end of a row"], p("End."));
  const after = await named(was, "North");
  expect((await refused(was, [{ after, text: "| East | Barge | 90 | paid |" }])).refused[0]?.said).toMatch(/^This row has 4 cells and the row beside it 2: /u);
  expect((await change(was, [{ after, text: "| East | Barge |" }], BY)).ok).toBe(true);
});

it("a picture that is moved is told as moved, and a tracked move can be rejected", async () => {
  const was = word(p("The harbour.") + para(picture) + p("The gate."), { image: "<svg/>" });
  const at = (await linesOf(was)).find((l) => l.pictures.length > 0);
  const edits = [{ remove: at?.line ?? "" }, { after: await named(was, "gate"), text: at?.text ?? "" }];
  expect(said((await changed(was, edits)).changes)).toEqual([{ kind: "moved", was: at?.text, now: at?.text, edit: 1, followed: undefined }]);
  const tracked = await changed(was, edits, { tracked: true });
  expect(tracked.changes.map((c) => c.kind)).toEqual(["moved"]);
  expect(await texts(await decided(tracked.file, "reject"))).toEqual(await texts(was));
});

it("what a line's style says already, and a new page said in another way, are no changes between two versions", async () => {
  const head = (props = ""): string => p("What you pay", `${HEADING}${props}`);
  const broken = file(para(`${run("Handed over.")}<w:r><w:br w:type="page"/></w:r>`), head());
  for (const [a, b] of [[file(head()), file(head('<w:outlineLvl w:val="0"/>'))], [broken, file(p("Handed over."), head("<w:pageBreakBefore/>"))]] as const)
    expect([(await compared(a, b)).changes, (await compared(b, a)).changes]).toEqual([[], []]);
  expect((await compared(broken, file(p("Handed over."), head()))).changes).toHaveLength(1);
});

it("a new item that one version brings between items the other has made grey and slanted is grey and slanted too", async () => {
  const list = (look: string, ...items: readonly string[]): Uint8Array => file(...items.map((x) => para(run(x).replace("<w:r>", `<w:r>${look}`), { props: itemOf(1) })));
  const GREY = '<w:rPr><w:i/><w:color w:val="808080"/></w:rPr>';
  const base = list("", "Oars", "Keys");
  const r = await join({ base, theirs: list("", "Oars", "Ropes", "Keys"), now: list(GREY, "Oars", "Keys") }, BY);
  if (!r.ok || r.format !== "word") throw new Error("not joined");
  const lines = await texts(r.file);
  expect(lines.map((l) => l.replace(/Oars|Ropes|Keys/u, "x"))).toEqual([lines[0], lines[0], lines[0]].map((l) => l?.replace("Oars", "x")));
  expect(partOf(r.file).match(/<w:color w:val="808080"\/>/gu)?.length).toBeGreaterThanOrEqual(3);
});
