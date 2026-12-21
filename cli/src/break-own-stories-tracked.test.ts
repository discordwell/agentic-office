// A section break written under tracking inside a section with headers or footers of its own, in two shapes whose
// reject lost one of them: the section has a different first page, whose footer stays with the part where the section
// began, so the part after the break does not show it; and another section with its own footer follows. Each page keeps
// the footer it had, and Reject All gives the document back, its sections naming the footers they named.
import { chmodSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import {
  DEFAULT_LIMITS,
  mainDocumentPart,
  mintInitialAnchors,
  openPackage,
  partXml,
  rejectRevisions,
  revisionsOf,
} from "@agentic-office/service/core";
import { runAo } from "./cli.ts";
import { editBody, inserted, removeCopies } from "./testing/files.ts";
import { mainXml, wordFileWithParts, type StoryPart } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string, sect = ""): string =>
  `<w:p>${sect === "" ? "" : `<w:pPr>${sect}</w:pPr>`}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
// The page says it is upright, as the setup a tracked change records does.
const SETUP =
  '<w:pgSz w:w="11906" w:h="16838" w:orient="portrait"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
const ref = (id: string, type = "default"): string =>
  `<w:footerReference w:type="${type}" r:id="${id}"/>`;
const sect = (refs: string, more = ""): string => `<w:sectPr>${refs}${SETUP}${more}</w:sectPr>`;
const footer = (id: string, words: string): StoryPart => ({
  id,
  file: `${id}.xml`,
  kind: "footer",
  blocks: para(words),
});
const BODY = [para("Method."), para("Three visits were made."), para("Results.")];

/** A cover with no footer, then a section whose first page has a footer apart from its other pages'. */
const firstPage = (): string =>
  wordFileWithParts(
    "Limpets.docx",
    [
      para("Limpet survey", sect("")),
      ...BODY,
      para("Nine were found."),
      sect(`${ref("rest")}${ref("opens", "first")}`, "<w:titlePg/>"),
    ].join(""),
    [footer("rest", "Page of the survey"), footer("opens", "Survey opens")],
  );
/** Three sections, each with a footer of its own. */
const threeOwn = (): string =>
  wordFileWithParts(
    "Limpets.docx",
    [
      para("Limpet survey", sect(ref("one"))),
      ...BODY,
      para("Nine were found.", sect(ref("two"))),
      para("Sources."),
      sect(ref("three")),
    ].join(""),
    [footer("one", "Cover"), footer("two", "Survey"), footer("three", "Appendix")],
  );

const sections = (xml: string): string[] => xml.match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/gu) ?? [];
/** The main part once every pending change of the file is rejected. */
function rejected(file: string): string {
  const r = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!r.ok) throw new Error(r.refusal.detail);
  let k = 0;
  const entropy = { bytes: (n: number) => new Uint8Array(n).map((_, i) => (i === n - 1 ? ++k : 0)) };
  const state = { doc: r.doc, anchors: mintInitialAnchors(r.doc, entropy) };
  const { doc } = rejectRevisions(state, revisionsOf(r.doc).entries.map((e) => e.key));
  const read = partXml(doc, mainDocumentPart(doc));
  return read?.ok === true ? read.xml.text : "";
}
const footers = (file: string): string[] =>
  readFileSync(join(`${file}.ao`, "header-footer.md"), "utf8")
    .split("\n")
    .flatMap((l) => /^\{\w+\} (.*)$/u.exec(l)?.[1] ?? []);

async function broken(file: string): Promise<string> {
  await runAo(["open", file], {});
  editBody(file, inserted("Three visits were made.", "⟦section break · next page⟧"));
  const saved = await runAo(["save", file, "--track"], {});
  expect(saved.exit, saved.text).toBe(0);
  return saved.text;
}

describe("a tracked section break inside a section with footers of its own", () => {
  it("is saved where the section has a different first page, whose footer stays on that page", async () => {
    const file = firstPage();
    const was = mainXml(file);
    await broken(file);
    expect(footers(file)).toEqual([
      "[section 2 · footer] Page of the survey",
      "[section 2 · first-page footer] Survey opens",
      "[section 3 · footer] Page of the survey",
    ]);
    expect(sections(mainXml(file))).toHaveLength(3);
    expect(sections(rejected(file))).toEqual(sections(was));
  });

  it("is saved where the section after it has its own too", async () => {
    const file = threeOwn();
    const was = mainXml(file);
    await broken(file);
    expect(footers(file)).toEqual([
      "[section 1 · footer] Cover",
      "[section 2 · footer] Survey",
      "[section 3 · footer] Survey",
      "[section 4 · footer] Appendix",
    ]);
    expect(sections(mainXml(file))).toHaveLength(4);
    expect(sections(rejected(file))).toEqual(sections(was));
  });

  it("takes words changed on the first page's footer in the same save", async () => {
    const file = firstPage();
    await runAo(["open", file], {});
    editBody(file, inserted("Three visits were made.", "⟦section break · next page⟧"));
    const path = join(`${file}.ao`, "header-footer.md");
    chmodSync(path, 0o644);
    writeFileSync(path, readFileSync(path, "utf8").replace("Survey opens", "Survey starts"));
    const saved = await runAo(["save", file, "--track"], {});
    expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
    expect(footers(file)).toContain("[section 2 · first-page footer] Survey starts");
  });
});
