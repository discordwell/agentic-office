// The word that decides a ↳ line is read in either form and in capitals too: accept or accepted, reject or rejected,
// resolve or resolved. Each used to be put back as unknown but the one form the guide names.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { SAVES } from "./testing/lists.ts";
import { decided, par, run, wordsOf } from "./testing/word-links.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const BY = 'w:author="Odo Pelt" w:date="2026-03-02T08:00:00Z"';
const struck = `<w:del w:id="90" ${BY}>${run("ten ").replaceAll("w:t", "w:delText")}</w:del>`;
const put = `<w:ins w:id="91" ${BY}>${run("fifteen ")}</w:ins>`;
const lock = (): string =>
  wordFile("Lock.docx", par(run("Boats wait "), struck, put, run("minutes.")) + par(run("Water is free.")));
const under = (file: string): string[] => bodyLines(file).filter((l) => l.includes("↳"));

/** The file with each ↳ line's first word turned to `word`, saved. */
async function turned(file: string, from: string, word: string, flags: readonly string[] = []) {
  editBody(file, (lines) => lines.map((l) => l.replace(`↳ ${from} `, `↳ ${word} `)));
  return runAo(["save", file, ...flags], {});
}

describe.each(SAVES)("saved $how", ({ flags }) => {
  it.each([
    ["rejected", "Boats wait ten minutes."],
    ["Rejected", "Boats wait ten minutes."],
    ["REJECT", "Boats wait ten minutes."],
    ["accepted", "Boats wait fifteen minutes."],
    ["Accepted", "Boats wait fifteen minutes."],
    ["ACCEPT", "Boats wait fifteen minutes."],
  ])("↳ %s decides the change", async (word, reads) => {
    const file = lock();
    await runAo(["open", file], {});
    const out = await turned(file, "pending", word, flags);
    expect(out.exit, out.text).toBe(0);
    for (const how of ["accept", "reject"] as const) expect(wordsOf(decided(file, how))).toBe(`${reads}Water is free.`);
    expect(under(file)).toEqual([]);
  });
});

it.each(["resolve", "Resolved", "RESOLVED"])("↳ %s resolves the comment", async (word) => {
  const file = lock();
  await runAo(["open", file], {});
  editBody(file, (lines) =>
    lines.flatMap((l) => (l.includes("Water") ? [l, '  ↳ comment on "Water": From the tap?'] : [l])),
  );
  await runAo(["save", file], {});
  const out = await turned(file, "comment", word);
  expect(out.exit, out.text).toBe(0);
  expect(under(file).some((l) => l.includes("↳ resolved #"))).toBe(true);
});
