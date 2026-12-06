// A content control bound to the file's title, in a header, is filled as the guide says, by its words between the
// quotes. The save writes the title property too, which Word fills such a control from when it opens the file.
import { chmodSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const BINDING =
  '<w:dataBinding w:prefixMappings="xmlns:ns0=\'http://schemas.openxmlformats.org/package/2006/metadata/core-properties\' xmlns:ns1=\'http://purl.org/dc/elements/1.1/\'" w:xpath="/ns0:coreProperties[1]/ns1:title[1]" w:storeItemID="{6C3C8BC8-F283-45AE-878A-BAB7291924A1}"/>';
const TITLE = `<w:p><w:sdt><w:sdtPr><w:alias w:val="Title"/><w:id w:val="5"/>${BINDING}<w:text/></w:sdtPr><w:sdtContent><w:r><w:t>Contract Management Manual</w:t></w:r></w:sdtContent></w:sdt></w:p>`;

describe("a control bound to the file's title", () => {
  it("is filled by its words between the quotes, in the header and in the file's title", async () => {
    const file = wordFile(
      "Manual.docx",
      "<w:p><w:r><w:t>Chapter 1.</w:t></w:r></w:p>",
      TITLE,
      "Contract Management Manual",
    );
    await runAo(["open", file], {});
    const path = join(`${file}.ao`, "header-footer.md");
    const was = readFileSync(path, "utf8");
    expect(was).toContain('⟦control "Contract Management Manual"⟧');
    chmodSync(path, 0o644);
    writeFileSync(
      path,
      was.replace("Contract Management Manual", "Construction Management Manual"),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.text).not.toMatch(/Not written|Not saved/u);
    expect(saved.exit).toBe(0);
    expect(mainXml(file, "/word/header1.xml")).toContain("Construction Management Manual");
    expect(mainXml(file, "/docProps/core.xml")).toContain(
      "<dc:title>Construction Management Manual</dc:title>",
    );
  });
});
