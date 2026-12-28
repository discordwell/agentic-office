// Page heads and feet, paper and sections as a program reads and changes them, and what of other pages stays.
import { expect, test } from "vitest";
import { read, type Edit, type Head, type HeadPages, type Section } from "../index.ts";
import { changed, decided, linesOf, named, refused } from "../testing/calls.ts";
import { png } from "../testing/pictures.ts";
import { para, partOf, run, table, word } from "../testing/word.ts";

const PAGE = '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>';
const ends = para("", { props: `<w:sectPr>${PAGE}</w:sectPr>` });
const PLAIN = word(para(run("The quay is mended.")) + para(run("The crane stands.")) + para(run("The gate is shut.")));
/** Three sections of A4 that show one header, "Harbour rules". */
const THREE = word(
  para(run("One.")) + ends.replace("<w:sectPr>", '<w:sectPr><w:headerReference w:type="default" r:id="rIdHead"/>') + para(run("Two.")) + ends + para(run("Three.")),
  { header: para(run("Harbour rules")) },
).slice();

async function sections(file: Uint8Array): Promise<readonly Section[]> {
  const r = await read(file);
  if (!r.ok || r.format !== "word") throw new Error("no Word file");
  return r.facts.sections;
}
/** The words the pages of each section show at their head or foot. */
async function shown(file: Uint8Array, head: Head["head"], pages: HeadPages = "all"): Promise<string[]> {
  const lines = new Map((await linesOf(file)).map((l) => [l.line, l.text.replace(/^\[[^\]]*\] ?/u, "")]));
  return (await sections(file)).map(({ heads }) => {
    const own = heads.find((h) => h.head === head && h.pages === pages) ?? heads.find((h) => h.head === head && h.pages === "all");
    return (own?.lines ?? []).map((l) => lines.get(l)).join(" / ");
  });
}

test("a file with no footer gets one, with its words' marks, page number and count", async () => {
  const text = "[centered] **Harbour** page ⟦field PAGE⟧ of ⟦field NUMPAGES⟧\nPrinted in May";
  const r = await changed(PLAIN, [{ head: "footer", text }]);
  expect(await shown(r.file, "footer")).toEqual(['**Harbour** page ⟦field PAGE: "1"⟧ of ⟦field NUMPAGES: "1"⟧ / Printed in May']);
  expect(r.changes.map((c) => [c.kind, c.part, c.edit])).toEqual([["added", "footer", 0], ["added", "footer", 0]]);
  expect(r.changes[0]?.now).toMatch(/^\[section 1 · footer · centered\] /u);
});

test("a first or an even page gets its own header, and the footer it showed stays on it", async () => {
  const file = (await changed(PLAIN, [{ head: "header", text: "All" }, { head: "footer", text: "Foot" }])).file;
  for (const pages of ["first", "even"] as const) {
    const r = await changed(file, [{ head: "header", pages, text: "Apart" }]);
    expect([await shown(r.file, "header", pages), await shown(r.file, "footer", pages)]).toEqual([["Apart"], ["Foot"]]);
    expect([await shown(r.file, "header"), await shown(r.file, "footer")]).toEqual([["All"], ["Foot"]]);
  }
});

test("a header for one section leaves those of the sections round it", async () => {
  const r = await changed(THREE, [{ head: "header", section: 2, text: "Two alone" }]);
  expect(await shown(r.file, "header")).toEqual(["Harbour rules", "Two alone", "Harbour rules"]);
  const even = await changed(THREE, [{ head: "header", pages: "even", section: 2, text: "Even of two" }]);
  expect(await shown(even.file, "header", "even")).toEqual(["Harbour rules", "Even of two", "Harbour rules"]);
  const line = await named(THREE, "Harbour rules");
  const twice = await refused(THREE, [{ head: "header", text: "Again" }]);
  expect(twice.refused.map((x) => [x.edit, x.code])).toEqual([[0, "head_exists"]]);
  expect(twice.refused[0]?.said).toContain(line);
});

test("the headers and footers that one call asks for do not stand in each other's way, in any order", async () => {
  const both = (await changed(PLAIN, [{ head: "header", text: "All" }, { head: "footer", text: "Foot" }])).file;
  const first = [{ head: "header", pages: "first", text: "Cover" }, { head: "footer", pages: "first", text: "Cover foot" }] as const;
  const r = await changed(both, first);
  expect([await shown(r.file, "header", "first"), await shown(r.file, "footer", "first")]).toEqual([["Cover"], ["Cover foot"]]);
  expect(r.changes.map((c) => [c.kind, c.edit])).toEqual([["added", 0], ["added", 1], ["pages", undefined]]);
  const each = [1, 2, 3].map((section): Edit => ({ head: "header", section, text: `Part ${section}` })).slice(1);
  for (const edits of [each, each.toReversed()]) expect(await shown((await changed(THREE, edits)).file, "header")).toEqual(["Harbour rules", "Part 2", "Part 3"]);
  expect((await refused(PLAIN, [first[0], first[0]])).refused.map((x) => [x.edit, x.code])).toEqual([[1, "head_named_twice"]]);
});

test("a first-page header of the file goes onto no later section that has its first page apart too", async () => {
  const apart = ends.replace("</w:sectPr>", "<w:titlePg/></w:sectPr>");
  const r = await changed(word(para(run("One.")) + ends + para(run("Two.")) + ends + para(run("Three.")) + apart + para(run("Four."))), [{ head: "header", pages: "first", text: "Cover" }]);
  expect(await shown(r.file, "header", "first")).toEqual(["Cover", "", "", ""]);
});

test("read says where a first page is apart and blank, and a header for the other pages has a note of it", async () => {
  const file = word(para(run("One.")) + ends.replace("</w:sectPr>", "<w:titlePg/></w:sectPr>") + para(run("Two.")));
  const r = await changed(file, [{ head: "header", text: "Running" }]);
  expect((await sections(r.file)).map((s) => s.heads.map((h) => [h.pages, h.lines.length]))).toEqual([[["all", 1], ["first", 0]], [["all", 1]]]);
  expect(r.notes.map((n) => n.code)).toEqual(["page_blank"]);
  const next = await changed(r.file, [{ head: "header", pages: "first", text: "Cover" }]);
  expect(await shown(next.file, "header", "first")).toEqual(["Cover", "Running"]);
});

test("a header's line takes words alone, a look alone before them, and its place as read gives it", async () => {
  const r = await changed(THREE, [{ head: "header", section: 2, text: "" }]);
  const line = (await linesOf(r.file)).find((l) => l.text.startsWith("[section 2 · header]"))?.line ?? "";
  for (const text of ["Part 2", "[section 2 · header] Part 2"]) expect(await shown((await changed(r.file, [{ line, text }])).file, "header")).toEqual(["Harbour rules", "Part 2", "Harbour rules"]);
  expect((await changed(r.file, [{ line, text: "[centered] Part 2" }])).changes[0]?.now).toBe("[section 2 · header · centered] Part 2");
  expect((await refused(PLAIN, [{ head: "header", text: "[Draft] of May" }])).refused.map((x) => x.code)).toEqual(["style_not_found"]);
});

test("a section's page changes alone, and the change says from what to what; tracked, it can be rejected", async () => {
  const page = { paper: "Letter", orientation: "landscape", margins: { left: 36 }, columns: 2 } as const;
  for (const section of [1, 3]) {
    const r = await changed(THREE, [{ section, page }], { tracked: true });
    const [was, now] = [await sections(THREE), await sections(r.file)];
    expect(now.map((s) => s.width)).toEqual(was.map((s, k) => (k === section - 1 ? 792 : s.width)));
    expect(now[section - 1]).toMatchObject({ height: 612, columns: 2, margins: { left: 36 } });
    expect(r.changes.map((c) => [c.kind, c.edit, c.revisions.length])).toEqual([["pages", 0, 1]]);
    expect(r.changes[0]?.what).toMatch(/^paper 595 × 842 pt → 792 × 612 pt · left margin 72 pt → 36 pt · columns 1 → 2/u);
    expect((await sections(await decided(r.file, "reject"))).map((s) => s.width)).toEqual(was.map((s) => s.width));
    expect((await sections(await decided(r.file, "accept"))).map((s) => s.width)).toEqual(now.map((s) => s.width));
  }
});

test("a new section starts at its line with its page, and a tracked one goes when it is rejected", async () => {
  const edits = [{ before: await named(PLAIN, "crane"), section: { orientation: "landscape", numbersFrom: 1 } as const }];
  const r = await changed(PLAIN, edits);
  const now = await sections(r.file);
  expect(now.map((s) => [Math.round(s.width), s.start, s.numbersFrom])).toEqual([[595, "nextPage", null], [842, "nextPage", 1]]);
  expect(r.changes.map((c) => [c.kind, c.edit])).toEqual([["added", 0], ["pages", 0]]);
  const back = await decided((await changed(PLAIN, edits, { tracked: true })).file, "reject");
  expect([(await linesOf(back)).map((l) => l.text), (await sections(back)).length]).toEqual([(await linesOf(PLAIN)).map((l) => l.text), 1]);
});

test("the page of the last section and words after its last line are two changes, each with its edit", async () => {
  const edits = [{ section: 3, page: { columns: 2 } }, { after: await named(THREE, "Three."), text: "More." }];
  for (const tracked of [false, true]) {
    const r = await changed(THREE, edits, { tracked });
    expect(r.changes.map((c) => [c.kind, c.line === null, c.edit, c.revisions.length > 0])).toEqual([["added", false, 1, tracked], ["pages", true, 0, tracked]]);
    expect(r.notes).toEqual([]);
  }
  expect((await refused(THREE, [edits[0], edits[0]] as Edit[])).refused.map((x) => [x.edit, x.code])).toEqual([[1, "page_named_twice"]]);
});

test("how a section starts, and a new section after a cover, can be rejected one change at a time", async () => {
  const start = await changed(THREE, [{ section: 3, page: { start: "continuous" } }], { tracked: true });
  expect((await sections(await decided(start.file, "reject"))).map((s) => s.start)).toEqual(["nextPage", "nextPage", "nextPage"]);
  const file = word(
    para(run("Cover.")) + para(run("Annex.")) + para(run("Annex, on.")) + ends.replace("<w:sectPr>", '<w:sectPr><w:headerReference w:type="first" r:id="rIdHead"/>').replace("</w:sectPr>", "<w:titlePg/></w:sectPr>") + para(run("End.")),
    { header: para(run("Harbour cover")) },
  );
  const r = await changed(file, [{ before: await named(file, "Annex."), section: { orientation: "landscape" } }], { tracked: true });
  const ids = r.changes.flatMap((c) => c.pending ?? []);
  expect(ids).toHaveLength(2);
  for (const order of [ids, ids.toReversed()]) {
    let back = r.file;
    for (const id of order) back = (await changed(back, [{ reject: id }])).file;
    expect((await linesOf(back)).map((l) => l.text)).toEqual((await linesOf(file)).map((l) => l.text));
  }
});

test("a page keeps the margin that no header may push down, and takes no more columns than have room", async () => {
  const file = word(para(run("One.")) + ends.replace('w:top="1440"', 'w:top="-1440"') + para(run("Two.")));
  expect(partOf((await changed(file, [{ section: 1, page: { columns: 3 } }])).file)).toContain('w:top="-1440"');
  expect((await refused(file, [{ section: 1, page: { columns: 13 } }])).refused[0]?.said).toContain("13 columns");
});

test("a table and a picture that no longer fit their page are named, and keep their widths", async () => {
  const file = word(table([["a", "b", "c"]]) + para(run("Between.")) + para(run("End.")));
  const shows = (await changed(file, [{ after: await named(file, "Between"), picture: { file: png(500, 100), alt: "A long wall" } }])).file;
  const r = await changed(shows, [{ section: 1, page: { paper: "A5" } }]);
  const lines = await linesOf(r.file);
  const at = (words: string): string | undefined => lines.find((l) => l.text.includes(words))?.line;
  expect(r.notes.map((n) => [n.code, n.line])).toEqual([["too_wide", at("⟦table")], ["too_wide", at("A long wall")]]);
  expect(partOf(r.file)).toContain('<w:gridCol w:w="3000"/>');
});

test("a page or head that cannot be made is refused by its edit", async () => {
  const one = async (edit: unknown): Promise<unknown> => (await refused(THREE, [edit as Edit])).refused.map((r) => r.code).join();
  expect(await one({ section: 4, page: { columns: 2 } })).toBe("section_unknown");
  expect(await one({ section: 1, page: { paper: "Foolscap" } })).toBe("page_unread");
  expect(await one({ section: 1, page: { margins: { left: 300, right: 300 } } })).toBe("invalid_input");
  expect(await one({ before: await named(THREE, "One."), section: {} })).toBe("no_section_here");
  expect(await one({ before: await named(THREE, "Harbour"), section: {} })).toBe("no_section_here");
  expect(await one({ head: "header", section: 2, text: "# A heading" })).toBe("not_words");
});

test("a header of a picture alone has its line, and its logo can be changed", async () => {
  const logo = '<w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml"><v:shape id="s1" style="width:100pt;height:50pt" alt="Old mark"/></w:pict></w:r>';
  const file = word(para(run("Text.")), { header: para(logo) });
  const [line] = (await linesOf(file)).filter((l) => l.part === "header");
  expect(line?.pictures.map((p) => p.alt)).toEqual(["Old mark"]);
  const r = await changed(file, [{ picture: line?.pictures[0]?.id ?? "", width: 60, alt: "New mark" }]);
  expect((await linesOf(r.file)).flatMap((l) => l.pictures)).toMatchObject([{ alt: "New mark", width: 60, height: 30 }]);
});
