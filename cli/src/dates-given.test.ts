// A date the user's files give is not named among the dates a Word save wrote that the file gives nowhere: a comment's
// date, which Word shows with it, and the words of the other Word files the Claude Code session opened. A tracked
// change of the session's own is dated by the session's clock, which gives no date; another author's gives its own,
// as does one the file held before the session, whoever the save is made as.
// ao's guide is no file of the user's.
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, inserted, removeCopies } from "./testing/files.ts";
import { withComments, wordFile } from "./testing/word.ts";

afterEach(() => {
  delete process.env["SOURCE_DATE_EPOCH"];
  removeCopies();
});

const HEAD =
  "Dates this save wrote that the file gives nowhere, each to check against the request:";
const r = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (text: string): string => `<w:p>${r(text)}</w:p>`;

/** The dates a receipt names, as quoted, in its order. */
function named(receipt: string): string[] {
  const lines = receipt.split("\n");
  const at = lines.indexOf(HEAD);
  if (at < 0) return [];
  const end = lines.findIndex((l, i) => i > at && !l.startsWith("- "));
  return lines
    .slice(at + 1, end < 0 ? undefined : end)
    .map((l) => /: "([^"]*)"$/u.exec(l)?.[1] ?? l);
}

async function saved(file: string, env: Record<string, string> = {}): Promise<string[]> {
  const out = await runAo(["save", file], env);
  expect(out.exit, out.text).toBe(0);
  return named(out.text);
}

describe("a Word save's dates", () => {
  it("count a comment's own date as given", async () => {
    const file = wordFile(
      "Allotment rota.docx",
      [
        p("The rota starts soon."),
        `<w:p>${r("Bring ")}<w:commentRangeStart w:id="3"/>${r("gloves")}<w:commentRangeEnd w:id="3"/><w:r><w:commentReference w:id="3"/></w:r>${r(".")}</w:p>`,
      ].join(""),
    );
    withComments(
      file,
      `<w:comment w:id="3" w:author="Tamsyn Roskear" w:date="2026-11-28T09:00:00Z" w:initials="TR"><w:p>${r("Gardening gloves only.")}</w:p></w:comment>`,
    );
    await runAo(["open", file], {});
    editBody(file, (ls) =>
      ls.map((l) =>
        l.endsWith("The rota starts soon.")
          ? l.replace("starts soon.", "was set on 28 November and ends on 9 May 2027.")
          : l,
      ),
    );
    expect(await saved(file)).toEqual(["9 May 2027"]);
  });

  it("do not count a date ao's own guide shows as an example", async () => {
    const file = wordFile("Allotment rota.docx", [p("The rota starts soon.")].join(""));
    await runAo(["open", file], {});
    editBody(file, (ls) => ls.map((l) => l.replace("starts soon.", "runs to 3 Nov 2025.")));
    expect(await saved(file)).toEqual(["3 Nov 2025"]);
  });

  it("do not count the day a tracked change of the session's own carries, and count another author's", async () => {
    process.env["SOURCE_DATE_EPOCH"] = String(Date.UTC(2027, 0, 20, 10) / 1000);
    const own = wordFile(
      "Issue log.docx",
      [p("Revision C, December 2026."), p("Notes follow.")].join(""),
    );
    await runAo(["open", own, "--track"], {});
    editBody(own, inserted("Revision C", "The notes were checked."));
    await saved(own);
    editBody(own, inserted("The notes were checked.", "Revision D, January 2027."));
    const theirs = wordFile(
      "Issue log.docx",
      [
        p("Revision C, December 2026."),
        `<w:p><w:ins w:id="4" w:author="Tamsyn Roskear" w:date="2027-01-15T09:00:00Z">${r("Notes follow.")}</w:ins></w:p>`,
      ].join(""),
    );
    await runAo(["open", theirs, "--track"], {});
    editBody(theirs, inserted("Revision C", "Revision D, January 2027."));
    expect({ own: await saved(own), theirs: await saved(theirs) }).toEqual({
      own: ["January 2027"],
      theirs: [],
    });
  });

  it("count the date of a pending change the file held before, though the save is made under its author's name", async () => {
    const by = 'w:author="Odo Pelt" w:date="2025-10-09T08:53:21Z"';
    const file = wordFile(
      "Hall fees.docx",
      [
        `<w:p>${r("The fee is ")}<w:del w:id="11" ${by}><w:r><w:delText>5,000</w:delText></w:r></w:del><w:ins w:id="12" ${by}>${r("7,000")}</w:ins>${r(" a year.")}</w:p>`,
        p("Doors open at six."),
      ].join(""),
    );
    await runAo(["open", file], {});
    editBody(file, (ls) => ls.map((l) => l.replace("open at six.", "open at seven.")));
    const out = await runAo(["save", file, "--author", "Odo Pelt"], {});
    expect(out.exit, out.text).toBe(0);
    expect(named(out.text)).toEqual([]);
  });

  it("count the words of a Word file the session opened beside it, open or closed", async () => {
    const guide = wordFile(
      "Club guide.docx",
      [p("Revision A, 12 February 2025."), p("Revision B, 3 June 2026.")].join(""),
    );
    const env = { CLAUDE_CODE_SESSION_ID: "dates-beside-1", AO_DATA: join(guide, "..", "data") };
    const target = wordFile(
      "Club rules.docx",
      [p("The rules."), p("Their history follows.")].join(""),
    );
    await runAo(["open", guide], env);
    await runAo(["open", target], env);
    editBody(target, inserted("Their history follows.", "Revision A, 12 February 2025."));
    const open = await saved(target, env);
    await runAo(["close", guide], env);
    editBody(target, inserted("Revision A", "Revision B, 3 June 2026; Revision C, 8 July 2027."));
    expect({ open, closed: await saved(target, env) }).toEqual({
      open: [],
      closed: ["8 July 2027"],
    });
  });
});
