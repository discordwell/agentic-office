// A fault that once harmed the reading of a long Word file: `ao open` printed its second half before its first.
import { afterEach, expect, it } from "vitest";
import { file, p } from "@agentic-office/calls/testing/word-folder";
import { HEADING } from "@agentic-office/calls/testing/word";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

it("open prints the parts of a long Word file in the text's order, and names the part to read on in", async () => {
  const log = (entries: number): string => written("Ferry log.docx", file(p("Tides", HEADING), ...Array.from({ length: entries }, (_, k) => p(`Entry ${k + 1} of the ferry log gives the hour, the tide and the number of boats at the slip.`))));
  const printed = (text: string): string[] => text.split("\n").filter((l) => /^body\/\S+\.md:$/u.test(l));
  const short = await runAo(["open", log(200)], {});
  expect([short.exit, printed(short.text)]).toEqual([0, ["body/01-tides.md:", "body/01-tides.2.md:"]]);
  const path = log(600);
  const long = await runAo(["open", path], {});
  const n = printed(long.text).length;
  expect(printed(long.text)[0]).toBe("body/01-tides.md:");
  expect(long.text).toContain(`read on in ${path}.ao/body/01-tides${n === 0 ? "" : `.${n + 1}`}.md.`);
});
