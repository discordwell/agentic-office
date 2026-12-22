// A comment whose range takes in kept words and then words a tracked deletion strikes ends its range, and has its
// reference, directly after those deleted words, before any insertion, as the developer ruled on 2026-12-17: neither
// Word nor LibreOffice then loses a word or the comment in any view, and Accept leaves it on the kept word. So ao
// writes it for its own comment on struck words, in a cell too, and for a thread a reply moves onto kept words, and a
// deletion that runs into a comment leaves its marks so. The folder and the receipt say it stays on the kept word; ao's
// accept keeps it there, and its reject gives it back on the kept word and the restored words. A comment of another
// author that a save leaves alone keeps the form it has.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, copied, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, withComments, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const r = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const p = (...runs: string[]): string => `<w:p>${runs.join("")}</w:p>`;
const HIS = 'w:author="Osric Quenby" w:date="2026-11-24T10:00:00Z"';
const start = (id: number): string => `<w:commentRangeStart w:id="${id}"/>`;
const end = (id: number): string => `<w:commentRangeEnd w:id="${id}"/>`;
const ref = (id: number): string => `<w:r><w:commentReference w:id="${id}"/></w:r>`;
const note = (id: number, t: string): string =>
  `<w:comment w:id="${id}" ${HIS} w:initials="OQ"><w:p>${r(t)}</w:p></w:comment>`;
const cell = (body: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${body}</w:tc>`;
const isUnder = (l: string): boolean => /^\s*↳ /u.test(l);

const KEPT = "Boats moor in the east dock.";
const GONE = "Guests may use the slipway on Sundays.";
const LAST = p(r("The office shuts at six."));
const STAYS = 'it stays on "dock." if the deletion is accepted';

const REF_RUN =
  '<w:r>(?:<w:rPr>(?:(?!</w:rPr>).)*</w:rPr>)?<w:commentReference w:id="\\d+"/></w:r>';
const MARK = `(?:<w:commentRange(?:Start|End) w:id="\\d+"/>|${REF_RUN})`;

/**
 * Whether comment `id` (the file's first, for null) has its range's end directly after a deletion and its reference's
 * run directly after the end, but for other comments' marks: both outside the deletion.
 */
function endsAfter(file: string, id: string | null): boolean {
  const xml = mainXml(file);
  const n = id ?? /<w:commentReference w:id="(\d+)"\/>/u.exec(xml)?.[1] ?? "";
  return new RegExp(
    `</w:del>${MARK}*<w:commentRangeEnd w:id="${n}"/>${MARK}*<w:r>(?:<w:rPr>(?:(?!</w:rPr>).)*</w:rPr>)?<w:commentReference w:id="${n}"/></w:r>`,
    "u",
  ).test(xml);
}

/** The words a comment's range holds, kept and deleted, each trimmed. */
function ranged(file: string): { kept: string; deleted: string } {
  const xml = mainXml(file);
  const inside = xml.slice(xml.indexOf("<w:commentRangeStart"), xml.indexOf("<w:commentRangeEnd"));
  const words = (tag: string): string =>
    [...inside.matchAll(new RegExp(`<w:${tag}\\b[^>]*>([^<]*)</w:${tag}>`, "gu"))]
      .map((m) => m[1])
      .join("")
      .trim();
  return { kept: words("t"), deleted: words("delText") };
}

/** A save of `file` through `edit`, tracked or direct, written; its receipt. */
async function saved(
  file: string,
  edit: (ls: string[]) => string[],
  track = true,
): Promise<string> {
  await runAo(["open", file, ...(track ? ["--track"] : [])], {});
  editBody(file, edit);
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  return out.text;
}

/** `cut` taken off the line that holds it, and with `quote`, a comment on those words under it. */
const strike =
  (cut: string, quote: string | null) =>
  (ls: string[]): string[] =>
    ls.flatMap((l) =>
      !isUnder(l) && l.includes(cut)
        ? [
            l.replace(cut, ""),
            ...(quote === null ? [] : [`  ↳ comment on "${quote}": Why close it?`]),
          ]
        : [l],
    );

const comments = (file: string): string[] =>
  bodyLines(file)
    .filter((l) => /↳ comment #/u.test(l))
    .map((l) => l.trim());

describe("a comment's range from kept words into a tracked deletion", () => {
  it("ends after the deletion with its reference after the end, for ao's own comment on a struck sentence", async () => {
    const file = wordFile("Dock rules.docx", p(r(`${KEPT} ${GONE}`)) + LAST);
    await saved(file, strike(` ${GONE}`, GONE));
    expect({ after: endsAfter(file, null), range: ranged(file) }).toEqual({
      after: true,
      range: { kept: "dock.", deleted: GONE },
    });
  });

  it("does so in a table cell", async () => {
    const file = wordFile(
      "Dock rules.docx",
      `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid><w:tr>${cell(p(r("Dock")))}${cell(p(r(`${KEPT} ${GONE}`)))}</w:tr></w:tbl>${LAST}`,
    );
    await saved(file, strike(` ${GONE}`, GONE));
    expect(endsAfter(file, null)).toBe(true);
  });

  it("ends after the words it quotes where the deletion runs on, the deletion still read as one", async () => {
    const file = wordFile("Dock rules.docx", p(r(`${KEPT} ${GONE}`)) + LAST);
    await saved(file, strike(` ${GONE}`, "Guests may use the slipway"));
    const lines = bodyLines(file).filter((l) => /↳ (your pending|comment)/u.test(l));
    expect({ after: endsAfter(file, null), range: ranged(file), lines: lines.length }).toEqual({
      after: true,
      range: { kept: "dock.", deleted: "Guests may use the slipway" },
      lines: 2,
    });
  });

  it("ends after the deletion for another author's comment a tracked deletion runs into", async () => {
    const file = wordFile(
      "Dock rules.docx",
      p(
        r("Boats moor in the "),
        start(4),
        r("east dock. Guests may"),
        end(4),
        ref(4),
        r(" use the slipway on Sundays."),
      ) + LAST,
    );
    withComments(file, note(4, "Which dock?"));
    await saved(file, strike(" Guests may use the slipway on Sundays.", null));
    expect({ after: endsAfter(file, "4"), range: ranged(file) }).toEqual({
      after: true,
      range: { kept: "east dock.", deleted: "Guests may" },
    });
  });

  it("ends after the deletion, before the insertion, for a comment inside a stretch struck and typed whole", async () => {
    const old = "Guests may use the slipway on Sundays from nine until the bell at noon";
    const file = wordFile(
      "Dock rules.docx",
      p(
        r("Boats moor in the east "),
        start(4),
        r("dock. Guests may use the slipway"),
        end(4),
        ref(4),
        r(" on Sundays from nine until the bell at noon."),
      ) + LAST,
    );
    withComments(file, note(4, "Which dock?"));
    await saved(file, (ls) =>
      ls.map((l) =>
        isUnder(l) ? l : l.replace(old, "No visitor launches a craft without the harbour master"),
      ),
    );
    const xml = mainXml(file);
    expect({
      after: endsAfter(file, "4"),
      kept: ranged(file).kept,
      insertionLater: xml.indexOf("<w:ins ") > xml.indexOf('<w:commentReference w:id="4"/>'),
    }).toEqual({ after: true, kept: "dock.", insertionLater: true });
  });

  it("ends after the deletion for a thread on deleted words that a reply moves onto the kept words before", async () => {
    const file = wordFile(
      "Dock rules.docx",
      p(
        r("Boats moor in the east dock. "),
        start(4),
        `<w:del w:id="9" ${HIS}><w:r><w:delText xml:space="preserve">${GONE}</w:delText></w:r>${end(4)}${ref(4)}</w:del>`,
      ) + LAST,
    );
    withComments(file, note(4, "Why close it?"));
    await saved(file, (ls) =>
      ls.flatMap((l) => (/↳ comment #1 /u.test(l) ? [l, "  ↳ reply #1: Storm damage."] : [l])),
    );
    expect(endsAfter(file, "4")).toBe(true);
  });
});

describe("ao's own comment on a struck sentence after a kept word", () => {
  it("is said, in the folder and the receipt, to stay on the kept word if the deletion is accepted", async () => {
    const file = wordFile("Dock rules.docx", p(r(`${KEPT} ${GONE}`)) + LAST);
    const receipt = await saved(file, strike(` ${GONE}`, GONE));
    expect({
      folder: comments(file).map((l) => l.includes(`so that Word shows it; ${STAYS})`)),
      receipt: receipt.split("\n").filter((l) => l.endsWith(`deleted words alone; ${STAYS}`))
        .length,
    }).toEqual({ folder: [true], receipt: 1 });
  });

  it("stays on the kept word after ao's accept, and comes back on the kept and restored words after its reject", async () => {
    const file = wordFile("Dock rules.docx", p(r(`${KEPT} ${GONE}`)) + LAST);
    await saved(file, strike(` ${GONE}`, GONE));
    const decided = async (verb: string) => {
      const copy = copied(file, "Dock rules.docx");
      const receipt = await saved(
        copy,
        (ls) => ls.map((l) => l.replace(/^(\s*↳ )your pending /u, `$1your ${verb} `)),
        false,
      );
      return { lines: comments(copy), taken: receipt.includes("went with the deletion") };
    };
    expect({ accept: await decided("accept"), reject: await decided("reject") }).toEqual({
      accept: { lines: ['↳ comment #1 by Author on "dock.": Why close it?'], taken: false },
      reject: { lines: [`↳ comment #1 by Author on "dock. ${GONE}": Why close it?`], taken: false },
    });
  });
});

describe("a comment the save leaves alone", () => {
  it("keeps Word's own form, its end and reference inside another author's deletion", async () => {
    const para = p(
      r("Boats moor in the east "),
      start(4),
      r("dock."),
      `<w:del w:id="9" ${HIS}><w:r><w:delText xml:space="preserve"> ${GONE}</w:delText></w:r>${end(4)}${ref(4)}</w:del>`,
    );
    const file = wordFile("Dock rules.docx", para + LAST);
    withComments(file, note(4, "Why close it?"));
    await saved(file, (ls) => ls.map((l) => l.replace("shuts at six", "shuts at seven")));
    expect(mainXml(file)).toContain(para);
  });

  it("keeps another author's deletion whole under a new comment on its first words", async () => {
    const del = `<w:del w:id="9" ${HIS}><w:r><w:delText xml:space="preserve"> ${GONE}</w:delText></w:r></w:del>`;
    const file = wordFile("Dock rules.docx", p(r(KEPT), del) + LAST);
    await saved(file, (ls) =>
      ls.flatMap((l) =>
        l.includes(KEPT) && !isUnder(l) ? [l, '  ↳ comment on "Guests may": Who?'] : [l],
      ),
    );
    expect((mainXml(file).match(/<w:del w:id="9"/gu) ?? []).length).toBe(1);
  });
});
