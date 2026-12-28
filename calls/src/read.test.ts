// What a program gets of a Word file it has as bytes: its lines, each with its names and its pending changes, and its
// facts.
import { expect, test } from "vitest";
import { read, type Line } from "./index.ts";
import { reading } from "./testing/calls.ts";
import { HEADING, ITEM, para, run, table, tracked, word } from "./testing/word.ts";

const texts = (lines: readonly Line[]): string[] => lines.map((l) => l.text);

test("a file's lines are its paragraphs, items and rows as the folder writes them, in their order", async () => {
  const { lines } = await reading(
    word(
      para(run("Mooring licence"), { props: HEADING }) +
        para(run("The licence runs for a year.")) +
        para(run("Dues are paid monthly."), { props: ITEM }) +
        table([["Berth", "Length"], ["Tern", "9 m"]]) +
        para(run("Signed for the club.")),
      { header: para(run("Heron Rowers")) },
    ),
  );
  expect(texts(lines)).toEqual([
    "# Mooring licence",
    "The licence runs for a year.",
    expect.stringMatching(/- ⟨1\.⟩ Dues are paid monthly\.$/u),
    expect.stringContaining("⟦table · 2 rows × 2 columns"),
    "| Berth | Length |",
    "| Tern | 9 m |",
    "Signed for the club.",
    expect.stringMatching(/\[section 1 · header.*\] Heron Rowers$/u),
  ]);
  expect(lines.map((l) => l.part)).toEqual([...Array(7).fill("body"), "header"]);
  expect(new Set(lines.map((l) => l.line)).size).toBe(lines.length);
});

test("the same bytes give the same names at every read", async () => {
  const file = word(para(run("The beam is tarred.")) + para(run("The beam is tarred.")) + para(run("The loft is swept.")));
  const [one, two] = await Promise.all([reading(file), reading(file)]);
  expect(two).toEqual(one);
});

test("a line gives Word's own id where the file has one that names it alone, and null otherwise", async () => {
  const { lines } = await reading(
    word(
      para(run("The beam is tarred."), { id: "1A2B3C4D" }) +
        para(run("The loft is swept.")) +
        para(run("The needles are kept dry."), { id: "0000000B" }) +
        para(run("The gate is shut."), { id: "2B3C4D5E" }) +
        para(run("The gate is painted."), { id: "2B3C4D5E" }),
    ),
  );
  expect(lines.map((l) => l.para)).toEqual(["1A2B3C4D", null, null, null, null]);
});

test("a line says where its paragraph stands: its XML part, and its number among that part's paragraphs", async () => {
  const box = (name: string): string =>
    `<${name}><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml"><v:textbox><w:txbxContent>${para(run("Mind the step."))}</w:txbxContent></v:textbox></v:shape></w:pict></${name}>`;
  const boxed = `<w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="wps" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">${box("w:r").slice(5, -6)}</mc:Choice>${box("mc:Fallback")}</mc:AlternateContent></w:r>`;
  const file = word(
    para(run("The gate is shut.")) + para(run("The step is steep.") + boxed) + table([["Berth", "Length"], ["Tern", "9 m"]]) + para(run("The beam is tarred.")),
    { header: para(run("Heron Rowers")) + para(run("Loft rules")) },
  );
  const { lines } = await reading(file);
  const at = (words: string): unknown => {
    const l = lines.find((x) => x.text.includes(words));
    return [l?.partName, l?.at];
  };
  const body = "/word/document.xml";
  expect(at("gate")).toEqual([body, 0]);
  expect(at("step is steep")).toEqual([body, 1]);
  // The two paragraphs of the box come next: the one shown and the one for an older program.
  expect(at("⟦table")).toEqual([body, 4]);
  expect(at("Berth")).toEqual([body, 4]);
  expect(at("Tern")).toEqual([body, 6]);
  expect(at("beam")).toEqual([body, 8]);
  expect(at("Heron")).toEqual(["/word/header1.xml", 0]);
  expect(at("Loft rules")).toEqual(["/word/header1.xml", 1]);
});

test("a line's pending changes say who made them, when, and what they put in or take out", async () => {
  const { lines } = await reading(
    word(
      para(run("The beam is ") + tracked("del", 11, "oiled") + tracked("ins", 12, "tarred") + run(".")) +
        para(run("The loft is swept.")),
    ),
  );
  const by = { author: "Tove Berg", date: "2027-03-02T09:00:00Z" };
  expect(lines.map((l) => l.pending)).toEqual([
    [
      { id: "11", kind: "deletion", text: "oiled", ...by },
      { id: "12", kind: "insertion", text: "tarred", ...by },
    ],
    [],
  ]);
  expect(lines[0]?.text).toBe("The beam is tarred.");
});

test("only the lines of a part, and only those that hold the words asked for, through bold and in any case", async () => {
  const bold = "<w:r><w:rPr><w:b/></w:rPr><w:t>loft</w:t></w:r>";
  const file = word(para(run("Sweep the ") + bold + run(" weekly.")) + para(run("The beam is tarred.")), {
    header: para(run("Loft rules")),
  });
  expect(texts((await reading(file, { find: "The LOFT weekly" })).lines)).toEqual(["Sweep the **loft** weekly."]);
  expect(texts((await reading(file, { find: "loft" })).lines)).toHaveLength(2);
  expect(texts((await reading(file, { find: "loft", part: "header" })).lines)).toEqual([
    expect.stringMatching(/Loft rules$/u),
  ]);
  expect((await reading(file, { find: "kiln" })).lines).toEqual([]);
});

test("the facts of a file: whether it tracks changes, how it is locked, whether it is signed, its language and pages", async () => {
  const plain = await reading(word(para(run("The beam is tarred."))));
  expect(plain.facts).toMatchObject({ tracks: false, locked: null, signed: false, language: "en-US" });
  const a4 = { width: 595.3, height: 841.9, margins: { top: 72, right: 72, bottom: 72, left: 72 }, columns: 1 };
  expect(plain.facts.sections).toEqual([{ line: null, start: "nextPage", ...a4, numbersFrom: null, heads: [] }]);

  const origin = "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin";
  const held = await reading(
    word(para(run("The beam is tarred.")), {
      settings: '<w:trackRevisions/><w:documentProtection w:edit="comments" w:enforcement="1"/>',
      rels: `<Relationship Id="rIdSigned" Type="${origin}" Target="_xmlsignatures/origin.sigs"/>`,
    }),
  );
  expect(held.facts).toMatchObject({
    tracks: true,
    locked: { to: "comments", open: false, password: false },
    signed: true,
  });
});

test("each section names the line that ends it", async () => {
  const wide = '<w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="720" w:footer="720" w:gutter="0"/><w:cols w:num="2"/></w:sectPr>';
  const { lines, facts } = await reading(
    word(para(run("The plan of the berths.")) + para("", { props: wide }) + para(run("The beam is tarred."))),
  );
  const [plan, rest] = facts.sections;
  expect(plan).toMatchObject({ width: 841.9, height: 595.3, columns: 2, margins: { top: 36 } });
  expect(lines.find((l) => l.line === plan?.line)?.text).toContain("⟦section break");
  expect(rest?.line).toBeNull();
});

test("what is no Word file is refused with a code, and nothing is read", async () => {
  const code = async (bytes: Uint8Array): Promise<string | undefined> => {
    const r = await read(bytes);
    return r.ok ? undefined : r.refused[0]?.code;
  };
  expect(await code(new TextEncoder().encode("The beam."))).toBe("format_not_served");
  expect(await code(new TextEncoder().encode("{\\rtf1 The beam.}"))).toBe("format_not_served");
  expect(await code(word(para(run("The beam."))).slice(0, 900))).toBe("file_unreadable");
});

test("words that begin with a dash are shown with no backslash where nothing could take the dash for an item", async () => {
  const file = word(table([["Berth", "Dues"], ["-", "-5"]]) + para(run("-5 °C is no frost.")) + para(run("- 4"), { props: ITEM }));
  expect(texts((await reading(file)).lines).slice(1)).toEqual(["| Berth | Dues |", "| - | -5 |", "-5 °C is no frost.", "- ⟨1.⟩ - 4"]);
});
