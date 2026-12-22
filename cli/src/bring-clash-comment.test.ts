// A clash ao bring leaves out is set aside in a comment, which a person reads in Word with no receipt beside it: it
// says that the change clashes, and with whose. A take reads the change out of those words as before, and bringing the
// same copy again writes no second comment, nor beside one in the words before the clash was named.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, removeCopies } from "./testing/files.ts";
import { del, ins, p, r, turn, undated } from "./testing/pond.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const MERRIN = 'w:author="Merrin Tolvane" w:date="2026-11-03T09:00:00Z"';
const HEDDA = 'w:author="Hedda Wrenfold" w:date="2026-11-04T10:00:00Z"';

const PLAIN = p(r("The hall is locked at ten."));
const LATER = p(r("The hall is locked at "), del(14, MERRIN, "ten"), ins(15, MERRIN, "half past ten"), r("."));
const SOONER = p(r("The hall is locked "), del(35, HEDDA, "at ten"), ins(36, HEDDA, "by eight"), r("."));
const hall = (name: string, line: string): string => wordFile(name, p(r("House rules.")) + line);
const HERS =
  'Agent: Hedda Wrenfold suggested: replace "at ten" with "by eight". This clashes with Merrin Tolvane\'s change of the same words.';

async function bring(file: string, ...copies: readonly string[]): Promise<string> {
  const b = await runAo(["bring", file, ...copies], {});
  expect(b.exit, b.text).toBe(0);
  return b.text;
}

describe.each([
  ["another copy's change", PLAIN, [LATER, SOONER]],
  ["a change pending in the file", LATER, [SOONER]],
])("a change that clashes with %s", (_, line, copies) => {
  const both = async (): Promise<string> => {
    const file = hall("Hall.docx", line);
    await bring(file, ...copies.map((c, k) => hall(`Hall ${k + 1}.docx`, c)));
    return file;
  };

  it("is in a comment that says so, and with whose", async () => {
    expect(undated(await both())).toEqual([HERS]);
  });

  it("is taken from that comment in its own words", async () => {
    const file = await both();
    turn(file, (l) => l.includes("Hedda Wrenfold suggested: "), "comment", "pending");
    const s = await runAo(["save", file], {});
    expect(s.exit, s.text).toBe(0);
    expect(bodyLines(file).find((l) => l.includes("The hall"))).toMatch(/The hall is locked by eight\.$/u);
    expect(mainXml(file)).toContain('w:author="Hedda Wrenfold" w:date="2026-11-04T10:00:00Z"');
    expect(undated(file)).toEqual([]);
  });

  it("has one comment, however often its copy is brought", async () => {
    const file = await both();
    await runAo(["bring", file, hall("Hall again.docx", SOONER)], {});
    expect(undated(file)).toEqual([HERS]);
  });
});
