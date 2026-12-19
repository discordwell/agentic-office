// A number typed before a new or retyped list line's words that the saved line shows all the same was not dropped: the
// receipt says a typed number was dropped only where the saved line shows another number than the one typed.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const p = (t: string): string => `<w:p><w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;
const STEPS = ["Open the flue.", "Lay the kindling.", "Strike a match.", "Close the door."];
const DROPPED = /^- note: body\.md line \d+: the typed number was dropped; the document numbers the line$/mu;

/** A file whose four steps a first save made the items 1. to 4. of a numbered list, its folder open. */
async function listed(): Promise<string> {
  const file = wordFile("Stove card.docx", [p("Lighting"), ...STEPS.map(p)].join(""));
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (ls) =>
    ls.map((l) => {
      const k = STEPS.findIndex((s) => l.endsWith(s));
      return k < 0 ? l : l.replace(STEPS[k] ?? "", `${k + 1}. ${STEPS[k] ?? ""}`);
    }),
  );
  const first = await runAo(["save", file], {});
  expect(first.exit, first.text).toBe(0);
  expect(bodyLines(file).filter((l) => /- ⟨[1-4]\.⟩ /u.test(l))).toHaveLength(4);
  return file;
}

/** The file saved with `line` typed after its last step. */
async function typedAfter(line: string): Promise<{ file: string; text: string }> {
  const file = await listed();
  editBody(file, (ls) => ls.flatMap((l) => (l.endsWith(STEPS[3] ?? "") ? [l, line] : [l])));
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  return { file, text: out.text };
}

describe("a number typed before a list line's words", () => {
  it("is not said to be dropped where a line typed 3. after the item 4. starts a list at 3", async () => {
    const { file, text } = await typedAfter("3. Bank the coals.");
    expect(bodyLines(file).some((l) => l.endsWith("- ⟨3.⟩ Bank the coals."))).toBe(true);
    expect(text).not.toMatch(DROPPED);
  });

  it("is not said to be dropped where a line typed 5. after the item 4. goes on as 5", async () => {
    const { file, text } = await typedAfter("5. Bank the coals.");
    expect(bodyLines(file).some((l) => l.endsWith("- ⟨5.⟩ Bank the coals."))).toBe(true);
    expect(text).not.toMatch(DROPPED);
  });

  it("is said to be dropped where a line typed 1. after the item 4. goes on as 5", async () => {
    const { file, text } = await typedAfter("1. Bank the coals.");
    expect(bodyLines(file).some((l) => l.endsWith("- ⟨5.⟩ Bank the coals."))).toBe(true);
    expect(text).toMatch(DROPPED);
  });

  /** The file saved with its item 2. retyped with `number` in place of its ⟨2.⟩. */
  async function retyped(number: string): Promise<{ file: string; text: string }> {
    const file = await listed();
    editBody(file, (ls) =>
      ls.map((l) => (l.endsWith(`⟨2.⟩ ${STEPS[1] ?? ""}`) ? l.replace("⟨2.⟩", number) : l)),
    );
    const out = await runAo(["save", file], {});
    expect(out.exit, out.text).toBe(0);
    expect(bodyLines(file).some((l) => l.endsWith(`- ⟨2.⟩ ${STEPS[1] ?? ""}`))).toBe(true);
    return { file, text: out.text };
  }

  it("is not said to be dropped where an item 2. retyped as 2. stays the item 2.", async () => {
    expect((await retyped("2.")).text).not.toMatch(DROPPED);
  });

  it("is said to be dropped where an item 2. retyped as 7. stays the item 2.", async () => {
    expect((await retyped("7.")).text).toMatch(DROPPED);
  });
});
