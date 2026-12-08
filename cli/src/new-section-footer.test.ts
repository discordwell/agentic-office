// A footer line written for a section that the same save's new break makes: that section shows the footer of the one
// before it, as Word's new sections do, so the save says how to give it its own (own footer on its section line in
// body.md), not that it shows no footer (an interview-letters run of a weaker model lost turns to the latter).
import { chmodSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { wordFileWithParts } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const SECTION =
  '<w:sectPr><w:footerReference w:type="default" r:id="rIdFooter1"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';

it("a footer line for a section a new break makes is told the way to its own footer", async () => {
  const file = wordFileWithParts("Letters.docx", `${para("Letter one.")}${SECTION}`, [
    { id: "rIdFooter1", file: "footer1.xml", kind: "footer", blocks: para("Ref A") },
  ]);
  await runAo(["open", file], {});
  editBody(file, (lines) =>
    lines.flatMap((l) =>
      l.endsWith(" Letter one.")
        ? [l, "⟦section break · next page⟧", "Letter two."]
        : [l],
    ),
  );
  const hf = join(`${file}.ao`, "header-footer.md");
  const lines = readFileSync(hf, "utf8").split("\n").filter((l) => l !== "");
  const own = (lines[0] ?? "").replace(/^\{[0-9a-z]{6}\} /u, "").replace("section 1", "section 2");
  chmodSync(hf, 0o644);
  writeFileSync(hf, [...lines, own.replace("Ref A", "Ref B"), ""].join("\n"));
  const saved = await runAo(["save", file], {});
  expect(saved.text).not.toContain("shows no footer");
  expect(saved.text).toMatch(/own footer[^\n]*body\.md/u);
});
