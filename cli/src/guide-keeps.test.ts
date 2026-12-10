// What the Word guide tells a model to keep unless the user asks otherwise: a new section shows the header and footer
// of the one before (a copy of its own is one more to edit each time), and a merged cell stays whole.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { wordFileWithParts } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const cell = (text: string, merge = ""): string =>
  `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${merge}</w:tcPr>${para(text)}</w:tc>`;
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cell("09:00")}${cell("Yoga", '<w:vMerge w:val="restart"/>')}</w:tr><w:tr>${cell("09:30")}${cell("", "<w:vMerge/>")}</w:tr></w:tbl>`;
const SECTION =
  '<w:sectPr><w:footerReference w:type="default" r:id="rIdFooter1"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';

it("the guide keeps a new section's header and footer and a merged cell whole unless the user asks", async () => {
  const file = wordFileWithParts(
    "Survey.docx",
    `${para("Table 3")}${TABLE}${para("Notes")}${SECTION}`,
    [{ id: "rIdFooter1", file: "footer1.xml", kind: "footer", blocks: para("Issue 2") }],
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const guide = readFileSync(join(`${file}.ao`, "README.md"), "utf8");
  // A new section shows the one before's header and footer; a copy of its own is made only if the user asks.
  expect(guide).toMatch(
    /⟦section break · next page⟧ line ends a section, same header and footer;/u,
  );
  expect(guide).toMatch(/own footer or own header copies it to header-footer\.md if asked/u);
  // A merged cell stays whole unless the user asks to split it.
  expect(guide).toMatch(/\| \| splits it if asked/u);
});
