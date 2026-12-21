// A section's own footer asked on its line in body.md and its words written in header-footer.md in the same save: the
// save gives the section its own footer with those words, where it refused the words and told the agent to write own
// footer, which it had just written.
import { chmodSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFileWithParts } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const SETUP =
  '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
const BREAK = `<w:p><w:pPr><w:sectPr><w:footerReference w:type="default" r:id="rIdFoot"/>${SETUP}</w:sectPr></w:pPr></w:p>`;

const sections = (file: string): string[] =>
  mainXml(file).match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/gu) ?? [];
const textOf = (xml: string): string =>
  [...xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/gu)].map((m) => m[1] ?? "").join("");
/** The words of the footer section `k` (from 0) names as its own. */
function ownFooter(file: string, k: number): string {
  const id = /<w:footerReference w:type="default" r:id="([^"]+)"/u.exec(sections(file)[k] ?? "");
  const rels = mainXml(file, "/word/_rels/document.xml.rels");
  const target = new RegExp(`Id="${id?.[1] ?? "-"}"[^>]*Target="([^"]+)"`, "u").exec(rels)?.[1];
  return target === undefined ? "" : textOf(mainXml(file, `/word/${target}`));
}

it("gives a section its own footer with the words written for it in the save that asks for it", async () => {
  const north = para("To the ringers of the north tower.");
  const south = para("To the ringers of the south tower.");
  const file = wordFileWithParts(
    "Tower letters.docx",
    `${north}${BREAK}${south}<w:sectPr>${SETUP}</w:sectPr>`,
    [{ id: "rIdFoot", file: "footer1.xml", kind: "footer", blocks: para("Bell loft bulletin") }],
  );
  await runAo(["open", file], {});
  editBody(file, (ls) =>
    ls.map((l) =>
      l.endsWith("⟦end of the document⟧")
        ? l.replace("footer as the section before", "own footer")
        : l,
    ),
  );
  const hf = join(`${file}.ao`, "header-footer.md");
  chmodSync(hf, 0o644);
  const own = "[section 2 · footer] Bell loft bulletin, south";
  writeFileSync(hf, `${readFileSync(hf, "utf8").trimEnd()}\n${own}\n`);
  const saved = await runAo(["save", file], {});
  expect(saved.text).not.toContain("No line of header-footer.md");
  expect(saved.exit, saved.text).toBe(0);
  expect(ownFooter(file, 0)).toBe("Bell loft bulletin");
  expect(ownFooter(file, 1)).toBe("Bell loft bulletin, south");
  const second = readFileSync(hf, "utf8")
    .split("\n")
    .filter((l) => /\[section 2 · footer\]/u.test(l));
  expect(second).toHaveLength(1);
  expect(second[0]).toMatch(/ Bell loft bulletin, south$/u);
});
