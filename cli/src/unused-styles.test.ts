// The styles a file defines that no line uses, named in styles.md, so a new table can take a table style the file was
// made with.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { withStyles, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const DEFINED =
  '<w:style w:type="paragraph" w:customStyle="1" w:styleId="PlanNote"><w:name w:val="Plan Note"/><w:basedOn w:val="Normal"/><w:rPr><w:i/></w:rPr></w:style>' +
  '<w:style w:type="paragraph" w:customStyle="1" w:styleId="PlanBody"><w:name w:val="Plan Body"/><w:basedOn w:val="Normal"/></w:style>' +
  '<w:style w:type="table" w:customStyle="1" w:styleId="PlanGrid"><w:name w:val="Plan Grid"/><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="8" w:space="0" w:color="1F3864"/></w:tblBorders></w:tblPr></w:style>';

const BODY =
  '<w:p><w:pPr><w:pStyle w:val="PlanBody"/></w:pPr><w:r><w:t>The plan starts in June.</w:t></w:r></w:p>';

describe("styles a file defines and no line uses", () => {
  it("are named in styles.md, a paragraph style as its tag and a table style as a table's", async () => {
    const file = wordFile("Plan.docx", BODY);
    withStyles(file, DEFINED);
    await runAo(["open", file], {});
    const styles = readFileSync(join(`${file}.ao`, "styles.md"), "utf8").split("\n");
    const line = styles.find((l) => l.startsWith("Defined, on no line yet:")) ?? "";
    expect(line).toContain("[Plan Note]");
    expect(line).toContain("table Plan Grid");
    expect(line).not.toContain("Plan Body");
  });
});
