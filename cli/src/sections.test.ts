// A section's page setup in the Word folder: each section's paper, margins and header link show on the line where
// it ends, a changed [ ] sets them as Word's Page Setup does, and a new ⟦section break⟧ line splits a section, the
// new part following the one before's header and footer.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import type { OpenDocument } from "@agentic-office/contracts";
import {
  DEFAULT_LIMITS,
  mainDocumentPart,
  mintInitialAnchors,
  openPackage,
  packageParts,
  partXml,
  rejectRevisions,
  revisionsOf,
} from "@agentic-office/service/core";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const HEADER = para("Annual report");
/** A paragraph that ends an A4 section with a wide left margin, 108 pt, the others 72 pt. */
const WIDE_LEFT =
  '<w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="2160" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:pPr></w:p>';

/** Each section's properties of the main part, in order. */
const sections = (file: string): string[] =>
  mainXml(file).match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/gu) ?? [];
const readme = (file: string): string => readFileSync(join(`${file}.ao`, "README.md"), "utf8");
function opened(file: string): OpenDocument {
  const r = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!r.ok) throw new Error(r.refusal.detail);
  return r.doc;
}
/** Anchors for a review in the test: distinct, not lasting. */
const counted = (): { bytes: (n: number) => Uint8Array } => {
  let k = 0;
  return { bytes: (n) => new Uint8Array(n).map((_, i) => (i === n - 1 ? ++k : 0)) };
};

describe("sections", () => {
  it("the folder shows each section's page setup on the line where it ends", async () => {
    const file = wordFile("Report.docx", `${para("One.")}${WIDE_LEFT}${para("Two.")}`, HEADER);
    await runAo(["open", file], {});
    const lines = bodyLines(file).filter((l) => l !== "");
    expect(lines).toContainEqual(
      expect.stringMatching(
        /^\{[0-9a-z]{6}\} \[A4 portrait · margins 72 pt top, 72 pt right, 72 pt bottom, 108 pt left\] ⟦section break · next page⟧$/u,
      ),
    );
    expect(lines.at(-1)).toBe("[A4 portrait · margins 72 pt · own header] ⟦end of the document⟧");
    expect(readme(file)).toContain(
      "A section's page setup is in the [ ] of its ⟦section break⟧ or ⟦end of the document⟧ line",
    );
  });

  it("a section turned to landscape swaps its page's sides and turns its margins with the paper", async () => {
    const file = wordFile("Report.docx", `${para("One.")}${WIDE_LEFT}${para("Two.")}`);
    await runAo(["open", file], {});
    editBody(file, (lines) =>
      lines.map((l) =>
        l.replace("[A4 portrait · margins 72 pt top", "[A4 landscape · margins 72 pt top"),
      ),
    );
    const saved = await runAo(["save", file], {});
    expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
    const first = sections(file)[0] ?? "";
    expect(first).toMatch(/<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"\/>/u);
    // The portrait page's left margin is the landscape page's top: the binding edge stays where it was.
    expect(first).toMatch(/<w:pgMar w:top="2160" w:right="1440" w:bottom="1440" w:left="1440"/u);
  });

  it("new section break lines split a section, each new part following the one before's header and footer", async () => {
    const file = wordFile(
      "Report.docx",
      `${para("Intro.")}${para("Wide table here.")}${para("After.")}`,
      HEADER,
    );
    await runAo(["open", file], {});
    editBody(file, (lines) =>
      inserted(
        "Wide table here.",
        "[landscape] ⟦section break · next page⟧",
      )(inserted("Intro.", "⟦section break · next page⟧")(lines)),
    );
    const saved = await runAo(["save", file], {});
    expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
    expect(saved.text).toContain("section break added");
    const [first, second, last] = sections(file);
    expect(sections(file)).toHaveLength(3);
    expect(first).toContain('<w:headerReference w:type="default" r:id="rIdHeader1"/>');
    expect(second).toMatch(/<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"\/>/u);
    expect(second).not.toContain("headerReference");
    expect(last).toMatch(/<w:pgSz w:w="11906" w:h="16838"\/>/u);
    expect(last).not.toContain("headerReference");
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
    const headers = opened.ok
      ? packageParts(opened.doc).filter((p) => /header\d*\.xml$/u.test(p.name))
      : [];
    expect(headers).toHaveLength(1);
    expect(mainXml(file)).toMatch(
      /Intro\.[\s\S]*<w:sectPr[\s\S]*Wide table here\.[\s\S]*<w:sectPr[\s\S]*After\./u,
    );
    // A line written after a break the save made goes at the start of the section after it.
    editBody(file, inserted("⟦section break · next page⟧", "New words."));
    const again = await runAo(["save", file], {});
    expect({ exit: again.exit, text: again.text }).toMatchObject({ exit: 0 });
    expect(mainXml(file)).toMatch(
      /Intro\.[\s\S]*?<\/w:sectPr>[\s\S]*?New words\.[\s\S]*?Wide table here\./u,
    );
  });

  it("tracked, a new section break is an inserted paragraph mark and a page setup change a section change", async () => {
    // The header's section is split: tracked as untracked, the later part follows the one before, as its end line
    // says, and rejecting the break gives the section its header again.
    const file = wordFile(
      "Report.docx",
      `${para("One.")}${WIDE_LEFT}${para("Two.")}${para("Three.")}`,
      HEADER,
    );
    await runAo(["open", file, "--track"], {});
    editBody(file, (lines) =>
      inserted(
        "Two.",
        "⟦section break · continuous⟧",
      )(
        lines.map((l) =>
          l.replace("[A4 portrait · margins 72 pt top", "[A4 landscape · margins 72 pt top"),
        ),
      ),
    );
    editBody(file, (lines) =>
      lines.map((l) => l.replace("· own header] ⟦end", "· header as the section before] ⟦end")),
    );
    const saved = await runAo(["save", file], {});
    expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
    const xml = mainXml(file);
    expect(xml).toMatch(/<w:pPr><w:rPr><w:ins [^>]*\/><\/w:rPr><w:sectPr>/u);
    expect(sections(file)[0]).toMatch(
      /<w:sectPrChange [^>]*><w:sectPr><w:pgSz w:w="11906" w:h="16838" w:orient="portrait"\/>/u,
    );
    expect(sections(file)[2]).toContain('<w:type w:val="continuous"/>');
    expect(
      sections(file)
        .slice(1)
        .map((s) => s.includes('r:id="rIdHeader1"')),
    ).toEqual([true, false]);
    const doc = opened(file);
    const marks = revisionsOf(doc)
      .entries.filter((e) => e.kind === "para_mark_insertion")
      .map((e) => e.key);
    const rejected = rejectRevisions({ doc, anchors: mintInitialAnchors(doc, counted()) }, marks);
    const read = partXml(rejected.doc, mainDocumentPart(rejected.doc));
    const after = (read?.ok === true ? read.xml.text : "").match(
      /<w:sectPr\b[\s\S]*?<\/w:sectPr>/gu,
    );
    expect(after?.map((s) => s.includes('r:id="rIdHeader1"'))).toEqual([false, true]);
  });

  it("a split section's different first page and page number restart stay with its first part", async () => {
    const titled =
      '<w:p><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rIdHeader1"/><w:pgSz w:w="11906" w:h="16838"/><w:pgNumType w:fmt="decimal" w:start="1"/><w:titlePg/></w:sectPr></w:pPr></w:p>';
    const file = wordFile(
      "Report.docx",
      `${para("Cover.")}${para("Body.")}${titled}${para("End.")}`,
      HEADER,
      undefined,
      {},
      false,
    );
    await runAo(["open", file], {});
    editBody(file, inserted("Cover.", "⟦section break · next page⟧"));
    const saved = await runAo(["save", file], {});
    expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
    const [first, second] = sections(file);
    expect(first).toMatch(
      /<w:headerReference [^>]*\/><w:pgSz [^>]*\/>.*<w:pgNumType w:fmt="decimal" w:start="1"\/><w:titlePg\/>/u,
    );
    expect(second).toContain('<w:pgNumType w:fmt="decimal"/>');
    expect(second).not.toMatch(/titlePg|headerReference/u);
  });

  it("a page setup typed inside the break's ⟦ ⟧ is refused with where it goes", async () => {
    const file = wordFile("Report.docx", `${para("One.")}${para("Two.")}`);
    await runAo(["open", file], {});
    editBody(file, inserted("One.", "⟦section break · next page · landscape⟧"));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(1);
    expect(saved.text).toContain("[landscape] ⟦section break · next page⟧");
    expect(sections(file)).toHaveLength(1);
  });
});
