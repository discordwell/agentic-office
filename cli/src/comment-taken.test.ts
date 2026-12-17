// A save that takes away a comment no line deleted names it on a line of its own, with the line it was under and why,
// beside the count of the comments the file holds: an accept of the deletion that held its mark, a reject of the
// insertion that held it, or a direct save that deletes the paragraph or row it sat on takes it, as Word does.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { withComments, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const r = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const p = (...runs: string[]): string => `<w:p>${runs.join("")}</w:p>`;
const HERS = 'w:author="Ines Tolvard" w:date="2026-11-20T09:00:00Z"';
const ref = (id: number): string => `<w:r><w:commentReference w:id="${id}"/></w:r>`;
const note = (id: number, t: string): string =>
  `<w:comment w:id="${id}" ${HERS} w:initials="IT"><w:p>${r(t)}</w:p></w:comment>`;
/** A comment on kept words, which no decision takes. */
const KEPT = p(
  r("Call "),
  '<w:commentRangeStart w:id="8"/>',
  r("the office"),
  '<w:commentRangeEnd w:id="8"/>',
  ref(8),
  r(" first."),
);

/** The receipt of a save that turns every pending change of the file to `choice`. */
async function decided(body: string, choice: "accept" | "reject"): Promise<string> {
  const file = wordFile("Cover.docx", body + KEPT);
  withComments(file, note(7, "Lighting stays in.") + note(8, "Which office?"));
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (ls) => ls.map((l) => l.replace(/^(\s*↳ )pending /u, `$1${choice} `)));
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  return out.text;
}

describe("a comment a decision takes with its mark", () => {
  it("is named where an accept of the deletion that held it takes it", async () => {
    // Word's own form: the range starts at a kept word and ends, with its reference, inside the deletion.
    const text = await decided(
      p(
        r("Cover includes wiring "),
        '<w:commentRangeStart w:id="7"/>',
        r("and "),
        `<w:del w:id="3" ${HERS}><w:r><w:delText xml:space="preserve">lighting </w:delText></w:r><w:commentRangeEnd w:id="7"/>${ref(7)}</w:del>`,
        r("repairs."),
      ),
      "accept",
    );
    expect({
      count: /holds 1 comment\b/u.test(text),
      named:
        /^- note: body\.md line \d+: the comment "Lighting stays in\." went with the deletion it sat on: accepting a deletion removes its comments, as Word does\. To keep its point, add it again on kept words, or say it in your reply$/mu.test(
          text,
        ),
    }).toEqual({ count: true, named: true });
  });

  it("is named where a reject of the insertion that held it takes it", async () => {
    const text = await decided(
      p(
        r("Cover includes wiring "),
        `<w:ins w:id="3" ${HERS}>${r("and ")}<w:commentRangeStart w:id="7"/>${r("heating")}<w:commentRangeEnd w:id="7"/>${ref(7)}${r(" ")}</w:ins>`,
        r("repairs."),
      ),
      "reject",
    );
    expect({
      count: /holds 1 comment\b/u.test(text),
      named:
        /^- note: body\.md line \d+: the comment "Lighting stays in\." went with the insertion it sat on: rejecting an insertion removes its comments, as Word does\./mu.test(
          text,
        ),
    }).toEqual({ count: true, named: true });
  });
});

const on = (id: number, t: string): string =>
  `<w:commentRangeStart w:id="${id}"/>${r(t)}<w:commentRangeEnd w:id="${id}"/>${ref(id)}`;
const cell = (body: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${p(body)}</w:tc>`;
const row = (...cs: string[]): string => `<w:tr>${cs.map(cell).join("")}</w:tr>`;
const PRICES =
  '<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>' +
  `${row(r("Goods"), r("Cost"))}${row(on(7, "Rope"), r("4.20"))}${row(r("Chain"), r("9.80"))}</w:tbl>`;

describe("a comment a direct save takes with the words it sat on", () => {
  it.each([
    ["paragraph", p(r("Bring your own "), on(7, "awning"), r(".")), "Bring your own"],
    ["row", PRICES + p(r("Prices are per metre.")), "| Rope |"],
  ])("is named where the %s it sat on is deleted, its own line left", async (_what, body, line) => {
    const file = wordFile("Stall rules.docx", body + KEPT);
    withComments(file, note(7, "Lighting stays in.") + note(8, "Which office?"));
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, (ls) => ls.filter((l) => !(l.includes(line) && !/^\s*↳ /u.test(l))));
    const out = await runAo(["save", file], {});
    // The note names the comment's place as the deleted line's change line does: where that line was.
    const placeOf = (re: RegExp): string | undefined => re.exec(out.text)?.[1];
    expect({
      exit: out.exit,
      count: /holds 1 comment\b/u.test(out.text),
      named:
        /^- note: [^\n]*: the comment "Lighting stays in\." went with the words it sat on: deleting words removes their comments[^\n]*add it again on kept words/mu.test(
          out.text,
        ),
      place: placeOf(/^- note: (body\.md, was line \d+): the comment "Lighting stays in\."/mu),
      // The other comment alone is proven unchanged, not the one that went.
      unchanged: /^Proven unchanged:.*\b1 other comment\b/mu.test(out.text),
    }).toEqual({
      exit: 0,
      count: true,
      named: true,
      place: placeOf(/^- (body\.md, was line \d+): deleted /mu),
      unchanged: true,
    });
  });
});
