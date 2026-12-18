// A section's own header and footer, as Word's Link to Previous turned off makes them: own words on the line where a
// section ends give it a copy of the one it showed, which header-footer.md then shows under the section to edit, in
// either tracking mode; words that turn it back to the section before's link it again.
import { chmodSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, removeCopies } from "./testing/files.ts";
import { mainXml, wordFileWithParts, type StoryPart } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const SETUP =
  '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
const footerRef = (id: string): string => `<w:footerReference w:type="default" r:id="${id}"/>`;
/** An empty paragraph that ends a section with these references. */
const ends = (refs = ""): string =>
  `<w:p><w:pPr><w:sectPr>${refs}${SETUP}</w:sectPr></w:pPr></w:p>`;
/** The body's own section properties, which end its last section. */
const last = (refs = ""): string => `<w:sectPr>${refs}${SETUP}</w:sectPr>`;
const footer = (id: string, file: string, text: string, rels?: string): StoryPart => ({
  id,
  file,
  kind: "footer",
  blocks: para(text),
  ...(rels === undefined ? {} : { rels }),
});

const sections = (file: string): string[] =>
  mainXml(file).match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/gu) ?? [];
const textOf = (xml: string): string =>
  [...xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/gu)].map((m) => m[1] ?? "").join("");
const relsOf = (file: string, part: string): string =>
  mainXml(file, part.replace(/([^/]+)$/u, "_rels/$1.rels"));

/** The part the footer section `k` (from 0) shows: its own, or the nearest section's before it. */
function footerPart(file: string, k: number): string {
  const rels = relsOf(file, "/word/document.xml");
  for (let s = k; s >= 0; s--) {
    const id = /<w:footerReference w:type="default" r:id="([^"]+)"/u.exec(
      sections(file)[s] ?? "",
    )?.[1];
    const target = new RegExp(`Id="${id ?? "-"}"[^>]*Target="([^"]+)"`, "u").exec(rels)?.[1];
    if (target !== undefined) return `/word/${target}`;
  }
  return "";
}
const footerText = (file: string, k: number): string => textOf(mainXml(file, footerPart(file, k)));

const hfPath = (file: string): string => join(`${file}.ao`, "header-footer.md");
const hfLines = (file: string): string[] =>
  readFileSync(hfPath(file), "utf8")
    .split("\n")
    .filter((l) => l !== "");
function editHf(file: string, edit: (text: string) => string): void {
  chmodSync(hfPath(file), 0o644);
  writeFileSync(hfPath(file), edit(readFileSync(hfPath(file), "utf8")));
}
/** The section's line words on the body line that holds `marker`, replaced. */
const reworded = (marker: string, was: string, now: string) => (lines: string[]) =>
  lines.map((l) => (l.includes(marker) ? l.replace(was, now) : l));

/** The body's last line, ⟦end of the document⟧, which holds the last section's page setup. */
const endLine = (file: string): string =>
  bodyLines(file).find((l) => l.includes("end of the document")) ?? "";
/** The words that say the last section's footer is the section before's, with or without a header. */
const LINKED = /(header and )?footer as the section before/u;
const ownFooter = (lines: string[]): string[] =>
  lines.map((l) => (l.includes("end of the document") ? l.replace(LINKED, "own footer") : l));

/** Two letters, one section each; the first's footer the second shows too. */
const letters = (): string =>
  wordFileWithParts(
    "Letters.docx",
    `${para("Letter one.")}${ends(footerRef("rIdFooter1"))}${para("Letter two.")}${last()}`,
    [footer("rIdFooter1", "footer1.xml", "Ref 0412")],
  );

describe("a section's own header and footer", () => {
  it("own footer on the line where a section ends gives it a copy of the footer it showed, to edit", async () => {
    const file = letters();
    await runAo(["open", file], {});
    expect(hfLines(file)).toEqual([expect.stringMatching(/\[sections 1, 2 · footer\] Ref 0412$/u)]);
    editBody(file, reworded("end of the document", "footer as the section before", "own footer"));
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(saved.text).toContain("its own footer, a copy of the one it showed");
    expect(footerPart(file, 1)).not.toBe(footerPart(file, 0));
    expect([footerText(file, 0), footerText(file, 1)]).toEqual(["Ref 0412", "Ref 0412"]);
    const lines = hfLines(file);
    expect(lines).toEqual([
      expect.stringMatching(/^\{[0-9a-z]{6}\} \[section 1 · footer\] Ref 0412$/u),
      expect.stringMatching(/^\{[0-9a-z]{6}\} \[section 2 · footer\] Ref 0412$/u),
    ]);
    editHf(file, (t) => t.replace(/(\[section 2 · footer\] Ref )0412/u, "$10415"));
    const again = await runAo(["save", file], {});
    expect(again.exit, again.text).toBe(0);
    expect([footerText(file, 0), footerText(file, 1)]).toEqual(["Ref 0412", "Ref 0415"]);
  });

  it("a new section break line with own footer gives its section a copy, which the sections after it show", async () => {
    const file = wordFileWithParts(
      "Letters.docx",
      `${para("Letter one.")}${para("Letter two.")}${para("Letter three.")}${last(footerRef("rIdFooter1"))}`,
      [footer("rIdFooter1", "footer1.xml", "Ref 0412")],
    );
    await runAo(["open", file], {});
    editBody(file, (lines) =>
      inserted(
        "Letter two.",
        "[own footer] ⟦section break · next page⟧",
      )(inserted("Letter one.", "⟦section break · next page⟧")(lines)),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(sections(file)).toHaveLength(3);
    const parts = [0, 1, 2].map((k) => footerPart(file, k));
    expect(new Set(parts).size).toBe(2);
    expect(parts[2]).toBe(parts[1]);
    expect(hfLines(file)).toEqual([
      expect.stringMatching(/\[section 1 · footer\] Ref 0412$/u),
      expect.stringMatching(/\[sections 2, 3 · footer\] Ref 0412$/u),
    ]);
  });

  it("a copy for a middle section keeps every later section's footer and its lines' anchors", async () => {
    const file = wordFileWithParts(
      "Report.docx",
      `${para("Part one.")}${ends(footerRef("rIdFooter1"))}${para("Part two.")}${ends()}${para("Annex.")}${last(footerRef("rIdFooter2"))}`,
      [
        footer("rIdFooter1", "footer1.xml", "Main footer"),
        footer("rIdFooter2", "footer2.xml", "Annex footer"),
      ],
    );
    await runAo(["open", file], {});
    const annex = hfLines(file).find((l) => l.includes("Annex footer")) ?? "";
    editBody(file, (lines) => {
      const at = lines.findIndex((l) => l.includes("Part two."));
      return lines.map((l, i) =>
        i === at + 1 ? l.replace("footer as the section before", "own footer") : l,
      );
    });
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect([0, 1, 2].map((k) => footerText(file, k))).toEqual([
      "Main footer",
      "Main footer",
      "Annex footer",
    ]);
    // The annex footer's line keeps its anchor, and an edit by it reaches the annex's footer, not the copy.
    expect(hfLines(file)).toContain(annex);
    editHf(file, (t) =>
      t
        .replace("Annex footer", "Appendix footer")
        .replace(/(\[section 2 · footer\] )Main footer/u, "$1Part two footer"),
    );
    const again = await runAo(["save", file], {});
    expect(again.exit, again.text).toBe(0);
    expect([0, 1, 2].map((k) => footerText(file, k))).toEqual([
      "Main footer",
      "Part two footer",
      "Appendix footer",
    ]);
  });

  it("tracked, the copy is made as Word makes it and an edit in it is a tracked change", async () => {
    const file = letters();
    await runAo(["open", file, "--track"], {});
    editBody(file, reworded("end of the document", "footer as the section before", "own footer"));
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    editHf(file, (t) => t.replace(/(\[section 2 · footer\] Ref )0412/u, "$10415"));
    const again = await runAo(["save", file], {});
    expect(again.exit, again.text).toBe(0);
    const copy = mainXml(file, footerPart(file, 1));
    expect(copy).toMatch(/<w:del\b[^>]*>[\s\S]*0412[\s\S]*<w:ins\b[^>]*>[\s\S]*0415/u);
    expect(mainXml(file, footerPart(file, 0))).not.toMatch(/<w:(ins|del)\b/u);
  });

  it("a copy takes its source's relationships under their ids, so its links resolve", async () => {
    const link =
      '<w:p><w:hyperlink r:id="rIdWeb"><w:r><w:t>Our site</w:t></w:r></w:hyperlink></w:p>';
    const web =
      '<Relationship Id="rIdWeb" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.org/" TargetMode="External"/>';
    const file = wordFileWithParts(
      "Letters.docx",
      `${para("Letter one.")}${ends(footerRef("rIdFooter1"))}${para("Letter two.")}${last()}`,
      [{ id: "rIdFooter1", file: "footer1.xml", kind: "footer", blocks: link, rels: web }],
    );
    await runAo(["open", file], {});
    editBody(file, reworded("end of the document", "footer as the section before", "own footer"));
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    const copy = footerPart(file, 1);
    expect(mainXml(file, copy)).toContain('r:id="rIdWeb"');
    expect(relsOf(file, copy)).toMatch(/Id="rIdWeb"[^>]*Target="https:\/\/example\.org\/"/u);
  });

  it("words that turn a section's own footer back to the section before's link it, and its lines go", async () => {
    const file = wordFileWithParts(
      "Letters.docx",
      `${para("Letter one.")}${ends(footerRef("rIdFooter1"))}${para("Letter two.")}${last(footerRef("rIdFooter2"))}`,
      [
        footer("rIdFooter1", "footer1.xml", "Ref 0412"),
        footer("rIdFooter2", "footer2.xml", "Ref 0415"),
      ],
    );
    await runAo(["open", file], {});
    editBody(file, reworded("end of the document", "own footer", "footer as the section before"));
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(sections(file)[1]).not.toContain("footerReference");
    expect(footerText(file, 1)).toBe("Ref 0412");
    expect(hfLines(file)).toEqual([expect.stringMatching(/\[sections 1, 2 · footer\] Ref 0412$/u)]);
  });

  it("a new header-footer.md line for a section that shows the footer before it names the rewrite that works", async () => {
    const file = letters();
    await runAo(["open", file], {});
    editHf(file, (t) => `${t}[section 2 · footer] Ref 0415\n`);
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(1);
    expect(saved.text).toContain(
      "To give it its own, write own footer in the [ ] of the line in body.md where section 2 ends",
    );
    expect(footerText(file, 1)).toBe("Ref 0412");
  });

  it("own footer on a section whose properties name the footer the section before shows gives it a copy", async () => {
    for (const track of [[], ["--track"]]) {
      // Both sections name the first's footer, as python-docx's add_section writes them.
      const file = wordFileWithParts(
        "Letters.docx",
        `${para("Letter one.")}${ends(footerRef("rIdFooter1"))}${para("Letter two.")}${last(footerRef("rIdFooter1"))}`,
        [footer("rIdFooter1", "footer1.xml", "Ref 0412")],
      );
      await runAo(["open", file, ...track], {});
      expect(endLine(file)).toContain("footer as the section before");
      editBody(file, ownFooter);
      const saved = await runAo(["save", file], {});
      expect(footerPart(file, 1)).not.toBe(footerPart(file, 0));
      expect(saved.exit, saved.text).toBe(0);
      expect(sections(file)[1]?.match(/<w:footerReference /gu)).toHaveLength(1);
      editHf(file, (t) => t.replace(/(\[section 2 · footer\] Ref )0412/u, "$10415"));
      const again = await runAo(["save", file], {});
      expect(again.exit, again.text).toBe(0);
      expect([footerText(file, 0), footerText(file, 1)]).toEqual(["Ref 0412", "Ref 0415"]);
    }
  });

  it("a copy made in the save that changes its source's look takes the new look", async () => {
    const file = letters();
    await runAo(["open", file], {});
    editBody(file, ownFooter);
    editHf(file, (t) => t.replace("Ref 0412", "**Ref 0412**"));
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    const bold = /<w:b(?: [^>]*)?\/>[\s\S]*?Ref 0412/u;
    expect(mainXml(file, footerPart(file, 0))).toMatch(bold);
    expect(footerPart(file, 1)).not.toBe(footerPart(file, 0));
    expect(mainXml(file, footerPart(file, 1))).toMatch(bold);
  });

  it("a section's line names only the kinds it shows, and own of both where it shows one copies it and makes the other", async () => {
    const file = letters();
    await runAo(["open", file], {});
    const shown = endLine(file);
    editBody(file, (ls) =>
      ls.map((l) =>
        l.includes("end of the document") ? l.replace(LINKED, "own header and footer") : l,
      ),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(saved.text).toContain("its own header and footer");
    expect(footerPart(file, 1)).not.toBe(footerPart(file, 0));
    expect(footerText(file, 1)).toBe("Ref 0412");
    // Section 2 showed no header: it is given an empty one, as Word's Link to Previous turned off leaves it.
    expect(sections(file)[1]).toMatch(/<w:headerReference w:type="default"/u);
    expect(sections(file)[0]).not.toMatch(/<w:headerReference/u);
    expect(shown).toContain("· footer as the section before]");
  });

  it("own header where a section shows none, by its line or by a header-footer.md line, gives it one", async () => {
    const file = letters();
    await runAo(["open", file], {});
    editBody(file, (ls) =>
      ls.map((l) =>
        l.includes("end of the document")
          ? l.replace(LINKED, "own header · footer as the section before")
          : l,
      ),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(sections(file)[1]).toMatch(/<w:headerReference w:type="default"/u);
    expect(hfLines(file).some((l) => /\[section 2 · header\]$/u.test(l.trimEnd()))).toBe(true);
    const fresh = letters();
    await runAo(["open", fresh], {});
    editHf(fresh, (t) => `${t}[section 2 · header] Notepaper\n`);
    const placed = await runAo(["save", fresh], {});
    expect(placed.exit, placed.text).toBe(0);
    expect(hfLines(fresh).some((l) => l.endsWith("[section 2 · header] Notepaper"))).toBe(true);
    expect(footerPart(fresh, 1)).toBe(footerPart(fresh, 0));
  });

  it("a copy gives its VML shapes and permission ranges ids of their own", async () => {
    const blocks =
      '<w:p><w:permStart w:id="7" w:edGrp="everyone"/><w:r><w:pict><v:rect xmlns:o="urn:schemas-microsoft-com:office:office" id="Box100" o:spid="_x0000_s2049" style="width:20pt;height:10pt" fillcolor="silver"/></w:pict></w:r><w:r><w:t>Ref 0412</w:t></w:r><w:permEnd w:id="7"/></w:p>';
    const file = wordFileWithParts(
      "Letters.docx",
      `${para("Letter one.")}${ends(footerRef("rIdFooter1"))}${para("Letter two.")}${last()}`,
      [{ id: "rIdFooter1", file: "footer1.xml", kind: "footer", blocks }],
    );
    await runAo(["open", file], {});
    editBody(file, ownFooter);
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    const [source, copy] = [0, 1].map((k) => mainXml(file, footerPart(file, k)));
    const of = (xml: string | undefined, re: RegExp): string[] =>
      [...(xml ?? "").matchAll(re)].map((m) => m[1] ?? "");
    for (const re of [
      /<v:rect [^>]*\bid="([^"]+)"/gu,
      /o:spid="([^"]+)"/gu,
      /<w:permStart w:id="([^"]+)"/gu,
    ]) {
      expect(of(copy, re)).toHaveLength(1);
      expect(of(copy, re)).not.toEqual(of(source, re));
    }
    expect(of(copy, /<w:permEnd w:id="([^"]+)"/gu)).toEqual(
      of(copy, /<w:permStart w:id="([^"]+)"/gu),
    );
  });
});
