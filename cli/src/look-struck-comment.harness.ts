// ao look draws a Word file as it reads with its pending changes accepted. A comment whose range starts on a kept word
// and whose end and reference a pending deletion holds (Word's own form for a comment on words later deleted, and the
// form ao writes for a comment on struck words) goes with Accept, as in Word, and the kept word stays. LibreOffice
// reads such a comment's whole range as deleted, kept word included, so the drawing must still show that word. It runs
// the real soffice, SOFFICE or the one on the PATH.
import { afterEach, beforeAll, describe, expect, it } from "vitest";
import { sofficeOf } from "@agentic-office/host/soffice";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { withComments, wordFile } from "./testing/word.ts";

let env: NodeJS.ProcessEnv = {};
beforeAll(() => {
  const real = sofficeOf(process.env);
  if (real === null) throw new Error("the harness needs LibreOffice: set SOFFICE to its soffice");
  env = { PATH: process.env["PATH"] ?? "", SOFFICE: real };
});
afterEach(removeCopies);

const r = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const p = (...runs: string[]): string => `<w:p>${runs.join("")}</w:p>`;
const HIS = 'w:author="Osric Quenby" w:date="2026-11-24T10:00:00Z"';
const cell = (body: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${body}</w:tc>`;
const table = (a: string, b: string): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid><w:tr>${cell(a)}${cell(b)}</w:tr></w:tbl>`;

const KEPT = "Boats moor in the east dock.";
const GONE = "Guests may use the slipway on Sundays.";
const LAST = p(r("The office shuts at six."));

/** The first words ao look reports for page 1 of `file`. */
async function pageOne(file: string): Promise<string> {
  const look = await runAo(["look", file], env);
  expect(look.exit, look.text).toBe(0);
  return /^page 1\b[^:]*: (.*)$/mu.exec(look.text)?.[1] ?? "";
}

/** `file` opened with tracking, `GONE` taken off its line and commented on, and saved. */
async function strikeAndComment(file: string): Promise<void> {
  await runAo(["open", file, "--track"], env);
  editBody(file, (ls) =>
    ls.flatMap((l) =>
      l.includes(GONE)
        ? [l.replace(` ${GONE}`, ""), `  ↳ comment on "${GONE}": Why close it?`]
        : [l],
    ),
  );
  const saved = await runAo(["save", file], env);
  expect(saved.exit, saved.text).toBe(0);
}

describe("ao look on a comment on a sentence a tracked deletion strikes after a kept word", () => {
  it("draws the kept word when ao wrote the comment", async () => {
    const file = wordFile("Dock rules.docx", p(r(`${KEPT} ${GONE}`)) + LAST);
    await strikeAndComment(file);
    expect(await pageOne(file)).toBe("Boats moor in the east dock. The office shuts at six.");
  });

  it("draws the kept word in a table cell", async () => {
    const file = wordFile("Dock rules.docx", table(p(r("Dock")), p(r(`${KEPT} ${GONE}`))) + LAST);
    await strikeAndComment(file);
    expect(await pageOne(file)).toBe("Dock Boats moor in the east dock. The office shuts at six.");
  });

  it("draws the kept word of another author's comment written as Word writes it", async () => {
    const file = wordFile(
      "Dock rules.docx",
      p(
        r("Boats moor in the east "),
        '<w:commentRangeStart w:id="4"/>',
        r("dock."),
        `<w:del w:id="8" ${HIS}><w:r><w:delText xml:space="preserve"> ${GONE}</w:delText></w:r><w:commentRangeEnd w:id="4"/><w:r><w:commentReference w:id="4"/></w:r></w:del>`,
      ) + LAST,
    );
    withComments(
      file,
      `<w:comment w:id="4" ${HIS} w:initials="OQ"><w:p>${r("Why close it?")}</w:p></w:comment>`,
    );
    await runAo(["open", file], env);
    expect(await pageOne(file)).toBe("Boats moor in the east dock. The office shuts at six.");
  });
});
