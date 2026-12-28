// A line deleted together with the ↳ lines under it, a comment, a reply or another author's pending change: those
// ↳ lines go with their line's block, so the receipt says what became of them once, and never that a save put them
// back and the document keeps them. (A story's last paragraph is emptied, not deleted, and keeps them: not here.)
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const p = (t: string): string => `<w:p><w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;
const PUT_BACK = "a save puts back a ↳ line";

/** The receipt of a save that deletes the line holding `words` and every ↳ line under it. */
async function deleted(file: string, words: string, track: boolean): Promise<string> {
  editBody(file, (ls) => {
    const k = ls.findIndex((l) => l.includes(words));
    let end = k + 1;
    while (k >= 0 && /^\s*↳ /u.test(ls[end] ?? "")) end++;
    return k < 0 ? ls : [...ls.slice(0, k), ...ls.slice(end)];
  });
  const s = await runAo(track ? ["save", file, "--track"] : ["save", file], {});
  return s.text;
}

it.each([
  ["a comment, directly", ['  ↳ comment on "pots first": Check with the warden.'], false],
  ["a comment, tracked", ['  ↳ comment on "pots first": Check with the warden.'], true],
  [
    "a comment and its reply, directly",
    ['  ↳ comment on "pots first": Check with the warden.', "  ↳ reply #1: The warden agrees."],
    false,
  ],
] as const)("with %s: no line says a save put a ↳ line back", async (_, added, track) => {
  const file = wordFile(
    "Kiln log.docx",
    p("The kiln fires at dusk.") + p("Glaze the pots first.") + p("Stack the shelves loosely."),
  );
  await runAo(["open", file], {});
  for (const line of added) {
    editBody(file, (ls) =>
      ls.flatMap((l) =>
        l.includes(line.includes("reply") ? "↳ comment #1" : "pots first.") ? [l, line] : [l],
      ),
    );
    expect((await runAo(["save", file], {})).exit).toBe(0);
  }
  expect(bodyLines(file).filter((l) => /^\s*↳ /u.test(l))).toHaveLength(added.length);
  const said = await deleted(file, "Glaze the pots first.", track);
  expect(said).not.toContain(PUT_BACK);
  if (track) expect(bodyLines(file).join("\n")).toContain('on "pots first" (on deleted words only, which Word does not show)');
  else expect(said).toMatch(/went with the words it sat on/u);
});

it.each([
  ["directly", false],
  ["tracked", true],
] as const)(
  "with another author's pending insertion, %s: no line says a save put it back",
  async (_, track) => {
    const hers = 'w:author="Wenna Tarrow" w:date="2026-12-01T09:00:00Z"';
    const file = wordFile(
      "Notice.docx",
      p("The hall opens at nine.") +
        `<w:p><w:r><w:t xml:space="preserve">The rota moves to </w:t></w:r><w:ins w:id="71" ${hers}><w:r><w:t xml:space="preserve">the first </w:t></w:r></w:ins><w:r><w:t>Monday.</w:t></w:r></w:p>` +
        p("The office answers on weekdays."),
    );
    await runAo(["open", file], {});
    expect(await deleted(file, "The rota moves", track)).not.toContain(PUT_BACK);
  },
);
