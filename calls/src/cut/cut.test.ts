// Some lines of a Word file as a small one: they read as in the long file, with their numbers, notes, comments, tracked
// changes, tables and paper, and `places` says where each stands there.
import { DEFAULT_LIMITS, openPackage, packageParts } from "@agentic-office/service/core";
import { expect, test } from "vitest";
import { cut, type Cut, type WordLine } from "../index.ts";
import { linesOf, named, reading, texts } from "../testing/calls.ts";
import { commented, field, HEADING, ITEM, link, noteMark, para, partOf, run, table, tracked, word } from "../testing/word.ts";

async function cutOf(file: Uint8Array, ...words: string[]): Promise<Cut> {
  const r = await cut(file, await Promise.all(words.map((w) => named(file, w))));
  if (!r.ok) throw new Error(JSON.stringify(r.refused));
  return r;
}
const partsOf = (file: Uint8Array): string[] => {
  const r = openPackage(file, DEFAULT_LIMITS);
  return r.ok ? packageParts(r.doc).map((p) => p.name) : [];
};
/** Every line that a cut has of the long file, as the long file has it and as the cut does. */
async function pairs(file: Uint8Array, { file: small, places }: Cut): Promise<[WordLine, WordLine][]> {
  const [long, own] = [await linesOf(file), await linesOf(small)];
  return places.blocks.flatMap((p) =>
    long.flatMap((l): [WordLine, WordLine][] => {
      const there = own.find((x) => x.partName === p.partName && x.at === p.cutAt + l.at - p.at && x.text.startsWith("|") === l.text.startsWith("|"));
      return l.partName !== p.partName || l.at < p.at || l.at >= p.at + p.count || there === undefined ? [] : [[l, there]];
    }),
  );
}

const rules = word(
  para(run("Loft rules"), { props: HEADING }) +
    para(run("The loft is swept weekly."), { id: "1A2B3C4D" }) +
    ["Dues are paid monthly.", "The club keeps a list.", "A berth may not be let.", "Guests sign the book.", "Keys are handed back."]
      .map((t) => para(run(t), { props: ITEM }))
      .join("") +
    para(run("The gate is shut at dusk, see ") + link("rIdMap", run("the map")) + run(".")) +
    table([["Berth", "Length"], ["Tern", "9 m"], ["Heron", "7 m"]]) +
    para(run("The beam is tarred ") + link("rIdTar", run("in May")) + run(".")),
  { links: { rIdMap: "https://example.org/map", rIdTar: "https://example.org/tar" }, header: para(run("Heron Rowers")) },
);

test("a few lines come out as a small file that reads as they do, and places says where each stands", async () => {
  const small = await cutOf(rules, "swept", "gate is shut");
  expect(await texts(small.file)).toEqual(["The loft is swept weekly.", "The gate is shut at dusk, see [the map](https://example.org/map)."]);
  expect((await linesOf(small.file))[0]?.para).toBe("1A2B3C4D");
  expect(small.places.blocks).toEqual([
    { line: await named(rules, "swept"), partName: "/word/document.xml", at: 1, cutAt: 0, count: 1 },
    { line: await named(rules, "gate"), partName: "/word/document.xml", at: 7, cutAt: 1, count: 1 },
  ]);
  expect(small.notes).toEqual([]);
  // What no line of it needs stays behind: another line's link, the header.
  expect(partOf(small.file, "/word/_rels/document.xml.rels")).not.toContain("example.org/tar");
  expect(partsOf(small.file)).not.toContain("/word/header1.xml");
  expect(small.file.length).toBeLessThan(rules.length);
});

test("items keep the numbers they have in the long file, also after a gap, and places names the list each new one is of", async () => {
  const gap = await cutOf(rules, "club keeps", "berth may not", "Keys are");
  expect((await texts(gap.file)).slice(0, 3)).toEqual([
    expect.stringMatching(/⟨2\.⟩ The club keeps a list\.$/u),
    expect.stringMatching(/⟨3\.⟩ A berth may not be let\.$/u),
    expect.stringMatching(/⟨5\.⟩ Keys are handed back\.$/u),
  ]);
  expect(gap.places.lists).toEqual([{ list: expect.any(Number), of: 2 }]);
  // Lines that follow each other keep their list.
  const beside = await cutOf(rules, "club keeps", "berth may not");
  expect(beside.places.lists).toEqual([]);
  expect(partOf(beside.file)).toContain('<w:numId w:val="2"/>');
});

test("a row comes in its table, a table whole, and a file ends with a paragraph", async () => {
  const row = await cutOf(rules, "Heron |");
  expect(await texts(row.file)).toEqual([expect.stringContaining("⟦table · 1 row × 2 columns"), "| Heron | 7 m |", ""]);
  expect(row.places.blocks).toMatchObject([{ at: 12, cutAt: 0, count: 2 }]);
  expect((await texts((await cutOf(rules, "⟦table")).file)).slice(1, 4)).toEqual(["| Berth | Length |", "| Tern | 9 m |", "| Heron | 7 m |"]);
});

test("notes, comments with their answers and tracked changes come with their lines, and a struck paragraph with the next line", async () => {
  const struck = '<w:p><w:pPr><w:rPr><w:del w:id="21" w:author="Tove Berg" w:date="2027-03-02T09:00:00Z"/></w:rPr></w:pPr>' + tracked("del", 22, "The tar is kept inside.") + "</w:p>";
  const file = word(
    para(run("Rent is due in May.") + noteMark(1)) +
      struck +
      para(run("The beam is ") + tracked("del", 11, "oiled") + tracked("ins", 12, "tarred") + run(".") + noteMark(2)) +
      para(commented(3, run("The gate is shut."))) +
      para(commented(4, run("The needles are kept dry."))),
    { footnotes: { 1: "By noon.", 2: "In spring." }, comments: { 3: "By whom?", 4: "Which ones?" } },
  );
  const small = await cutOf(file, "beam", "gate");
  const all = await linesOf(small.file);
  expect(all.map((l) => l.text)).toEqual(["The beam is tarred.[^1]", "The gate is shut.", "[^1]: In spring."]);
  expect(all[0]?.pending.map((p) => p.id)).toEqual((await linesOf(file)).find((l) => l.text.includes("beam"))?.pending.map((p) => p.id));
  expect(partOf(small.file)).toContain('<w:numStart w:val="2"/>');
  expect(partOf(small.file, "/word/comments.xml")).toContain("By whom?");
  expect(partOf(small.file, "/word/comments.xml")).not.toContain("Which ones?");
  expect(partOf(small.file, "/word/footnotes.xml")).not.toContain("By noon.");
  // A note asked for by its own line brings the line its mark is on.
  expect(await texts((await cutOf(file, "By noon")).file)).toEqual(["Rent is due in May.[^1]", "[^1]: By noon."]);
});

test("each line has the paper of its section, and a line of a header stands in that header", async () => {
  const wide = '<w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
  const file = word(para(run("The plan of the berths.")) + para(run("Berths in use.")) + para("", { props: wide }) + para(run("The beam is tarred.")), { header: para(run("Heron Rowers")) + para(run("Loft rules")) });
  const both = await reading((await cutOf(file, "plan", "beam")).file);
  expect(both.facts.sections.map((s) => [s.width, s.margins.top])).toEqual([[841.9, 36], [595.3, 72]]);
  expect((await reading((await cutOf(file, "plan")).file)).facts.sections.map((s) => s.width)).toEqual([841.9]);
  const head = await cutOf(file, "Loft rules");
  expect((await linesOf(head.file)).filter((l) => l.part === "header").map((l) => l.text)).toEqual([expect.stringMatching(/Loft rules$/u)]);
  expect(head.places.blocks).toMatchObject([{ partName: "/word/header1.xml", at: 1, cutAt: 0 }]);
});

test("a line inside a field that runs over many reads as it does there", async () => {
  const char = (type: string): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
  const file = word(
    para(char("begin") + '<w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" </w:instrText></w:r>' + char("separate") + run("Dues 1")) +
      para(run("Keys 2")) +
      para(run("Guests 3") + char("end")) +
      para(run("Clause ") + field("REF _Ref1 \\r", "3") + run(" binds all.")),
  );
  for (const words of ["Dues 1", "Keys 2", "Guests 3"]) {
    const some = await pairs(file, await cutOf(file, words));
    expect(some.map(([long, own]) => own.text)).toEqual(some.map(([long]) => long.text));
    expect(some).toHaveLength(1);
  }
});

test("a name that is no line's is refused by its place in the list, and so is an empty list", async () => {
  const line = await named(rules, "swept");
  expect(await cut(rules, [line, "zzzzzz"])).toMatchObject({ ok: false, refused: [{ edit: 1, code: "line_unknown" }] });
  expect(await cut(rules, [])).toMatchObject({ ok: false, refused: [{ edit: null, code: "lines_missing" }] });
});
