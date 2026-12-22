// A line of a header or a footer that holds a field, a date or a cross-reference, moves among the lines there as a
// line of the body does: its paragraph goes to the new place, the field with it.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { fld, para, run } from "./testing/toc.ts";
import { mainXml, wordFileWithParts } from "./testing/word.ts";

afterEach(removeCopies);

const field = (code: string, shown: string): string =>
  `${fld("begin")}<w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r>${fld("separate")}${run(shown)}${fld("end")}`;

/** A letter whose header or footer has four lines, the second one with this field. */
const letter = (kind: "header" | "footer", code: string, shown: string): string =>
  wordFileWithParts(
    "Letter.docx",
    `<w:p><w:bookmarkStart w:id="1" w:name="_Ref1"/>${run("Tides")}<w:bookmarkEnd w:id="1"/></w:p><w:sectPr><w:${kind}Reference w:type="default" r:id="rIdPart"/></w:sectPr>`,
    [
      {
        id: "rIdPart",
        file: `${kind}1.xml`,
        kind,
        blocks: `${para("The pilot office")}<w:p>${run("Seen ")}${field(code, shown)}${run(".")}</w:p>${para("By the quay")}${para("Open at dawn")}`,
      },
    ],
  );

describe("a line with a field moved among the lines", () => {
  for (const kind of ["header", "footer"] as const)
    for (const [what, code, shown] of [
      ["a date", 'DATE \\@ "d MMMM"', "3 May"],
      ["a cross-reference", "REF _Ref1 \\h", "Tides"],
    ] as const)
      for (const args of [[], ["--track"]])
        it(`of a ${kind}, ${what}, goes with its field${args.length > 0 ? ", tracked" : ""}`, async () => {
          const file = letter(kind, code, shown);
          expect((await runAo(["open", file], {})).exit).toBe(0);
          const path = join(`${file}.ao`, "header-footer.md");
          const lines = readFileSync(path, "utf8").trimEnd().split("\n");
          const at = lines.findIndex((l) => l.includes("Seen "));
          const [held = ""] = lines.splice(at, 1);
          writeFileSync(path, `${[...lines, held].join("\n")}\n`);
          const out = await runAo(["save", file, ...args], {});
          expect(out.exit, out.text).toBe(0);
          expect(out.text).toMatch(/moved "Seen .*" here from line 2/u);
          const xml = mainXml(file, `/word/${kind}1.xml`);
          const last = xml.slice(xml.lastIndexOf("<w:p>"));
          expect(last).toContain(`<w:instrText xml:space="preserve"> ${code} </w:instrText>`);
          expect(last.replace(/<[^>]*>/gu, "")).toBe(`Seen  ${code} ${shown}.`);
        });
});
