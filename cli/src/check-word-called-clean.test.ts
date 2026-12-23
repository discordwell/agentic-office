// A copy of a Word file that its name calls clean holds no tracked change: ao check names those that it still holds.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { copied, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const BY = 'w:author="Petra Sandoe" w:date="2026-11-20T09:00:00Z"';
const run = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const TRACKED = `<w:p>${run("The rent is ")}<w:del w:id="1" ${BY}><w:r><w:delText>900</w:delText></w:r></w:del><w:ins w:id="2" ${BY}>${run("850")}</w:ins>${run(" pounds a month.")}</w:p>`;

async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

it("names the tracked changes of a copy called clean, and none in a copy of another name or in a clean one", async () => {
  const old = wordFile("Lease.docx", TRACKED);
  expect(await said(copied(old, "Lease - clean.docx"), old)).toEqual([
    '- the file: its name calls it clean, and it still holds tracked changes (1 insertion and 1 deletion), which whoever gets it can read, the words struck out too. Accept or reject them in this copy (ao open, then "accept" or "reject" for "pending" on each ↳ line), or take "clean" out of its name.',
  ]);
  expect(await said(copied(old, "Cleaning lease.docx"), old)).toEqual([]);
  const clean = wordFile("Lease_clean.docx", `<w:p>${run("The rent is 850 pounds a month.")}</w:p>`);
  expect((await said(clean, old)).filter((l) => l.includes("clean"))).toEqual([]);
});
