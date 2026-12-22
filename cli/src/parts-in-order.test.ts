// A long Word file's body is laid out in parts, body/01-tides.md, body/01-tides.2.md and on, and every answer that prints
// or lists them does so in the document's order: the first part first, and the tenth after the ninth, where their names
// sorted as plain text put the first part after the second, and the tenth before both.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { filesUnder } from "@agentic-office/host/store";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const entry = (n: number): string =>
  `Entry ${n} of the ferry log gives the hour, the tide and the number of boats at the slip.`;
/** One section of `n` entries, which no heading cuts. */
const logOf = (n: number): string =>
  wordFile(
    "Ferry log.docx",
    `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Tides</w:t></w:r></w:p>${[...Array(n).keys()].map((k) => `<w:p><w:r><w:t>${entry(k + 1)}</w:t></w:r></w:p>`).join("")}`,
  );
const PARTS = ["body/01-tides.md", ...[...Array(10).keys()].map((k) => `body/01-tides.${k + 2}.md`)];
const printed = (text: string): string[] => text.split("\n").filter((l) => /^body\/\S+\.md:$/u.test(l));

it("ao open prints a long Word file's first part first, and names the part to read on in", async () => {
  const file = logOf(1300);
  const open = await runAo(["open", file], {});
  expect(open.exit, open.text).toBe(0);
  const parts = filesUnder(`${file}.ao`).filter((p) => p.startsWith("body/"));
  expect(parts.slice(0, 11)).toEqual(PARTS);
  const whole = printed(open.text);
  expect(whole.length).toBeGreaterThan(0);
  expect(whole).toEqual(PARTS.slice(0, whole.length).map((p) => `${p}:`));
  expect(open.text).toContain(`read on in ${file}.ao/${PARTS[whole.length] ?? ""}.`);
  expect(readFileSync(join(`${file}.ao`, PARTS[0] ?? ""), "utf8")).toContain(entry(1));
  // Two parts, both whole in the answer.
  const short = await runAo(["open", logOf(200)], {});
  expect(printed(short.text)).toEqual(PARTS.slice(0, 2).map((p) => `${p}:`));
});
