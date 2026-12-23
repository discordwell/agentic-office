// ao check on a Word file with a field that begins and never ends, as a deleted last line of a contents list leaves it:
// the field is named, and the text after it counts as text.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { copied, removeCopies } from "./testing/files.ts";
import { fld, para, run, toc, type Line } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

async function findings(now: string, old?: string): Promise<string[]> {
  const { text } = await runAo(["check", now, ...(old === undefined ? [] : ["--against", old])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const HEADS = ["Berths", "Fees", "Water and power", "Winter"];
const SAID = "The yard office answers for this part and reads it again each spring with the people who berth here. ".repeat(4).trim();
const BODY = HEADS.map((h) => para(h, "Heading1") + para(`${h}. ${SAID}`)).join("");
const LINES = HEADS.map((h, i): Line => [1, h, String(i + 2)]);
const ended = (): string => wordFile("Slipway rules.docx", toc(LINES) + BODY);
const unended = (): string => wordFile("Slipway rules.docx", toc(LINES).replace(fld("end"), "") + BODY);
const MARK = '<w:r><w:fldChar w:fldCharType="end"/></w:r>';
const CONTENTS = `it begins and has no end mark, so that the file format takes it for no field, and its lines for typed words. Put ${MARK} at the end of its last line.`;

it("names a contents field whose end went, and takes none of the text after it for gone", async () => {
  expect(await findings(unended(), ended())).toEqual([`- the contents field: ${CONTENTS}`]);
  expect(await findings(unended())).toEqual([`- the contents field: ${CONTENTS}`]);
});

it("names another field by its code, and none that the old file had so", async () => {
  const dated = (end: string): string => wordFile("Slipway rules.docx", `<w:p>${run("Printed on ")}${fld("begin")}<w:r><w:instrText xml:space="preserve"> DATE \\@ "d MMMM" </w:instrText></w:r>${fld("separate")}${run("4 May")}${end}</w:p>${BODY}`);
  const now = dated("");
  expect(await findings(now, dated(fld("end")))).toEqual([
    `- the field DATE \\@ "d MMMM": it begins and has no end mark, so that the file format takes it for no field, and what it shows for typed words. Put ${MARK} after what it shows.`,
  ]);
  expect(await findings(now, copied(now, "was.docx"))).toEqual([]);
});
