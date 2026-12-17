// A tracked save's receipt names a rewritten stretch as the file holds it: the old words struck whole and the new
// typed whole, one deletion and one insertion, not the word spans the folder's diff sees between them. A change that
// stayed word by word reads as before.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

/** The receipt's change line for body.md line 1 after a tracked save that replaces `from` with `to`. */
async function changeLine(text: string, from: string, to: string): Promise<string> {
  const file = wordFile("Notes.docx", para(text));
  await runAo(["open", file, "--track"], {});
  editBody(file, (lines) => lines.map((l) => l.replace(from, to)));
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  return out.text.split("\n").find((l) => l.startsWith("- body.md line 1")) ?? "";
}

const RULE =
  "The tenant may keep one small dog in the flat, provided that it is kept on a lead in the shared hallways and garden at all times and is never left alone";
const NEW_RULE =
  "No animals of any kind may be brought into the building without the written consent of the landlord";

describe("a tracked save's change line", () => {
  it("names a stretch struck and typed whole as one deletion and one insertion, no word spans", async () => {
    const line = await changeLine(`${RULE}.`, RULE, NEW_RULE);
    expect({
      struck: /struck "The tenant may keep/u.test(line),
      typed: /typed "No animals of any kind/u.test(line),
      spans: (line.match(/→/gu) ?? []).length,
    }).toEqual({ struck: true, typed: true, spans: 0 });
  });

  it("names a change that stayed word by word by its word spans", async () => {
    const line = await changeLine(
      "Water the beds on Monday at noon.",
      "Monday at noon",
      "Friday at dusk",
    );
    expect({
      struck: line.includes("struck"),
      spans: (line.match(/→/gu) ?? []).length > 0,
    }).toEqual({
      struck: false,
      spans: true,
    });
  });
});

const run = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;

/** The change line of a tracked save that replaces RULE with NEW_RULE in a paragraph of `runs`, and takes off `cut`. */
async function rewritten(runs: string, cut = ""): Promise<string> {
  const file = wordFile("Notes.docx", `<w:p>${runs}</w:p>`);
  await runAo(["open", file, "--track"], {});
  editBody(file, (lines) =>
    lines.map((l) => (/^\s*↳ /u.test(l) ? l : l.replace(RULE, NEW_RULE).replace(cut, ""))),
  );
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  return out.text.split("\n").find((l) => l.startsWith("- body.md line 1")) ?? "";
}

describe("a tracked save's change line where the file holds two deletions", () => {
  it("names two side by side, one a run, as one deletion struck and typed whole", async () => {
    // Two runs of one look, as an accepted insertion that a comment split leaves them.
    const cut = RULE.indexOf(",");
    const line = await rewritten(run(RULE.slice(0, cut)) + run(`${RULE.slice(cut)}.`));
    expect({
      struck: /struck "The tenant may keep one small dog in the flat, provided/u.test(line),
      typed: /typed "No animals of any kind/u.test(line),
      spans: (line.match(/→/gu) ?? []).length,
    }).toEqual({ struck: true, typed: true, spans: 0 });
  });

  it("names a deletion with a kept sentence between it and a stretch struck whole as two changes", async () => {
    const line = await rewritten(
      run(`Rent is due by cheque. Keep the hall clean. ${RULE}.`),
      " by cheque",
    );
    expect({
      typed: /typed "No animals of any kind/u.test(line),
      spans: (line.match(/→/gu) ?? []).length,
    }).toEqual({ typed: true, spans: 1 });
  });
});
