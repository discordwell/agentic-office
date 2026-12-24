// A copy of a Word file that its name calls clean holds no tracked change: ao check names those that it still holds, and
// not those that it is meant to be without.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { copied, removeCopies } from "./testing/files.ts";
import { withComments, wordFile } from "./testing/word.ts";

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

it("says nothing of the changes a draft held once it is one no more by its name, unless it still holds some", async () => {
  const [settled, open] = [`<w:p>${run("The rent is 850 pounds a month.")}</w:p>`, `<w:p>${run("The gate is ")}<w:ins w:id="7" ${BY}>${run("shared")}</w:ins>${run(".")}</w:p>`];
  const draft = wordFile("Lease - draft.docx", TRACKED + open);
  const end = `<w:p>${run("The gate is shared.")}</w:p>`;
  expect(await said(wordFile("Lease.docx", settled + end), draft)).toEqual([]);
  expect(await said(wordFile("Lease - draft 2.docx", settled + end), draft)).toEqual([expect.stringMatching(/tracked changes .* are gone/u)]);
  expect(await said(wordFile("Lease.docx", settled + open), draft)).toEqual([expect.stringMatching(/tracked changes .* are gone/u)]);
});

it("says nothing of the changes and comments that a copy called clean is without, and names what else is gone", async () => {
  const table = `<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p>${run("Deposit: 1,700 pounds")}</w:p></w:tc></w:tr></w:tbl>`;
  const old = wordFile("Lease.docx", TRACKED + table + `<w:p>${run("The gate is shared.")}<w:r><w:commentReference w:id="3"/></w:r></w:p>`);
  withComments(old, `<w:comment w:id="3" w:author="Petra Sandoe" w:date="2026-11-20T09:00:00Z" w:initials="P"><w:p>${run("Ask them about the hedge.")}</w:p></w:comment>`);
  const settled = `<w:p>${run("The rent is 850 pounds a month.")}</w:p>`;
  const end = `<w:p>${run("The gate is shared.")}</w:p>`;
  expect(await said(wordFile("Lease - clean.docx", settled + table + end), old)).toEqual([]);
  expect(await said(wordFile("Lease - clean.docx", settled + end), old)).toEqual([expect.stringMatching(/table.* is gone/u)]);
  expect(await said(wordFile("Lease 2027.docx", settled + table + end), old)).toEqual([expect.stringMatching(/the comment "Ask them about the hedge\.".*tracked change.* gone/u)]);
});
