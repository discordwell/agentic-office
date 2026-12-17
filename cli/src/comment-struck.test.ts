// A comment on words a tracked deletion strikes: words of one deletion, a whole deletion, kept words and a deletion, a
// paragraph deleted with its mark, a deleted row, another author's pending deletion, and words an earlier save struck.
// Each is written and listed under the line the deletion is listed under. Word draws no comment whose range holds
// deleted words only, so its range takes in a kept word too. Reject of all gives the file back with the comment on the
// words it restores; Accept of all is the same save made directly. The comment's end and mark sit after its deletion
// (end-after.ts), so Accept leaves it on the kept words, but where a deleted row holds its mark, which goes with the
// row. Outside tracking the words go, and the refusal says so.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, copied, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const r = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const p = (t: string): string => `<w:p>${r(t)}</w:p>`;
const cell = (t: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${p(t)}</w:tc>`;
const row = (a: string, b: string): string => `<w:tr>${cell(a)}${cell(b)}</w:tr>`;
const HERS = 'w:author="Tamsin Brask" w:date="2026-12-01T08:00:00Z"';
const TERMS = [
  p("Corn Row Bakery terms"),
  p("The baker brings bread each day before seven to the booth."),
  p("The van comes on trading days and on public holidays."),
  p("The booth pays every bill within nineteen days of delivery."),
  p("Prices are fixed for the opening season."),
  p("Either of us may end these terms on nine weeks' notice."),
  `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${row("Goods", "Cost")}${row("Loaf", "2.10")}${row("Bun", "0.60")}</w:tbl>`,
  `<w:p>${r("Agreed ")}<w:del w:id="81" ${HERS}><w:r><w:delText xml:space="preserve">in spring </w:delText></w:r></w:del>${r("by the two of us.")}</w:p>`,
].join("");

type Edit = (lines: string[]) => string[];
const swap =
  (from: string, to = ""): Edit =>
  (ls) =>
    ls.map((l) => (/^\s*↳ /u.test(l) ? l : l.replace(from, to)));
const drop =
  (words: string): Edit =>
  (ls) =>
    ls.filter((l) => !l.includes(words));
/** A comment line under the line that holds `owner`, after its own ↳ lines. */
const comment =
  (owner: string, quote: string, text: string): Edit =>
  (ls) => {
    const at = ls.findIndex((l) => !/^\s*↳ /u.test(l) && l.includes(owner));
    let end = at + 1;
    while (end < ls.length && /^\s*↳ /u.test(ls[end] ?? "")) end++;
    return [...ls.slice(0, end), `  ↳ comment on "${quote}": ${text}`, ...ls.slice(end)];
  };
const both =
  (...es: Edit[]): Edit =>
  (ls) =>
    es.reduce((x, e) => e(x), ls);

interface Case {
  readonly name: string;
  /** The save's edit of the lines, and its comment line. */
  readonly edit: Edit;
  readonly note: Edit;
  /**
   * The line the comment is listed under, the words it quotes there, and the kept word its range takes in only so
   * that Word shows it (null: none).
   */
  readonly under: string;
  readonly quote: string;
  readonly kept: string | null;
  /** The comment stays once Accept takes its deletion: its mark is outside it, on or after kept words. */
  readonly stays: boolean;
}

const CASES: readonly Case[] = [
  {
    name: "words that are part of one deletion",
    edit: swap("each day before seven "),
    note: comment("The baker brings", "before seven", "Why no hour?"),
    under: "The baker brings bread to the booth.",
    quote: "each day before seven",
    kept: "bread",
    stays: true,
  },
  {
    name: "a whole deletion",
    edit: swap(" and on public holidays"),
    note: comment("The van comes", "and on public holidays", "Holidays are out."),
    under: "The van comes on trading days.",
    quote: "and on public holidays",
    kept: "days",
    stays: true,
  },
  {
    name: "kept words and the deletion after them",
    edit: swap(" within nineteen days"),
    note: comment("The booth pays", "every bill within nineteen days", "No term now."),
    under: "The booth pays every bill of delivery.",
    quote: "every bill within nineteen days",
    kept: null,
    stays: true,
  },
  {
    name: "a paragraph deleted with its mark, the comment under the next line",
    edit: drop("Prices are fixed"),
    note: comment("Either of us", "Prices are fixed for the opening season.", "Prices may move."),
    under: "Either of us may end",
    quote: "Prices are fixed for the opening season.",
    kept: "Either",
    stays: true,
  },
  {
    name: "a paragraph deleted with its mark, the comment in its place",
    edit: drop("Prices are fixed"),
    note: comment("The booth pays", "Prices are fixed for the opening season.", "Prices may move."),
    under: "Either of us may end",
    quote: "Prices are fixed for the opening season.",
    kept: "Either",
    stays: true,
  },
  {
    name: "a deleted table row",
    edit: drop("| Bun |"),
    note: comment("| Loaf |", "Bun", "No buns now."),
    under: "| Loaf |",
    quote: "Bun",
    kept: "Loaf 2.10",
    stays: false,
  },
];

/**
 * The words after "on" of a comment line on deleted words, and the mark of the kept word its range takes in, with,
 * where it `stays`, that Accept leaves it there.
 */
const onWords = (quote: string, kept: string | null, stays: boolean): string => {
  const after = stays ? `; it stays on "${kept ?? ""}" if the deletion is accepted` : "";
  return `on "${quote}"${kept === null ? "" : ` (its range takes in "${kept}" so that Word shows it${after})`}: `;
};

/** The kept and the deleted words a comment's range holds, in document order. */
function ranged(xml: string): { kept: string; deleted: string } {
  const at = xml.indexOf("<w:commentRangeStart");
  const to = xml.indexOf("<w:commentRangeEnd");
  const inside = at < 0 || to < at ? "" : xml.slice(at, to);
  const words = (tag: string): string =>
    [...inside.matchAll(new RegExp(`<w:${tag}\\b[^>]*>([^<]*)</w:${tag}>`, "gu"))]
      .map((m) => m[1])
      .join("");
  return { kept: words("t"), deleted: words("delText") };
}

const MARKS = /<w:(ins|del|moveFrom|moveTo|cellIns|cellDel|\w+PrChange)\b[^>]*>/gu;
const COMMENT_MARKS =
  /<w:commentRange(Start|End) w:id="\d+"\/>|<w:r>(<w:rPr><w:rStyle w:val="CommentReference"\/><\/w:rPr>)?<w:commentReference w:id="\d+"\/><\/w:r>/gu;
const CUT =
  /<w:r>((?:<w:rPr>(?:(?!<\/w:rPr>)[\s\S])*<\/w:rPr>)?)<w:t(?: xml:space="preserve")?>([^<]*)<\/w:t><\/w:r><w:r>\1<w:t(?: xml:space="preserve")?>([^<]*)<\/w:t><\/w:r>/u;
/** The main part without comment markers, two runs of one look side by side joined: Reject and Accept leave runs cut. */
function plain(xml: string): string {
  let now = xml.replace(COMMENT_MARKS, "");
  for (let was = ""; was !== now;) {
    was = now;
    now = now.replace(CUT, '<w:r>$1<w:t xml:space="preserve">$2$3</w:t></w:r>');
  }
  return now;
}

async function save(file: string, edit: Edit, track: boolean) {
  const flag = track ? ["--track"] : [];
  expect((await runAo(["open", file, ...flag], {})).exit).toBe(0);
  editBody(file, edit);
  return runAo(["save", file, ...flag], {});
}

/** Every pending line of the session's turned to `choice`, and saved. */
async function decided(file: string, choice: "accept" | "reject"): Promise<string> {
  editBody(file, (ls) => ls.map((l) => l.replace(/^(\s*↳ your )pending /u, `$1${choice} `)));
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  return mainXml(file);
}

const commentsOf = (file: string): number =>
  (mainXml(file, "/word/comments.xml").match(/<w:comment /gu) ?? []).length;

/** The ↳ lines under the line that holds `owner`. */
function listed(file: string, owner: string): string[] {
  const ls = bodyLines(file);
  const at = ls.findIndex((l) => !/^\s*↳ /u.test(l) && l.includes(owner));
  const out: string[] = [];
  for (let k = at + 1; k > 0 && /^\s*↳ /u.test(ls[k] ?? ""); k++) out.push((ls[k] ?? "").trim());
  return out;
}

describe("a comment on words a tracked save deletes", () => {
  it.each(CASES)("$name: is written where Word draws it, and listed", async (c) => {
    const file = wordFile("Corn Row Bakery terms.docx", TERMS);
    const out = await save(file, both(c.edit, c.note), true);
    expect(out.exit, out.text).toBe(0);
    const words = ranged(mainXml(file));
    expect({ kept: words.kept.trim() !== "", deleted: words.deleted }).toEqual({
      kept: true,
      deleted: expect.stringContaining(c.quote.split(" ").at(-1) ?? ""),
    });
    const said = listed(file, c.under).find((l) => l.startsWith("↳ comment #"));
    expect(said).toContain(onWords(c.quote, c.kept, c.stays));
  });

  it.each(CASES)(
    "$name: Reject of all gives the file back with the comment, Accept of all is the direct save",
    async (c) => {
      const made = wordFile("Corn Row Bakery terms.docx", TERMS);
      const direct = copied(made, "direct.docx");
      expect((await save(direct, c.edit, false)).exit).toBe(0);
      const rejected = copied(made, "reject.docx");
      expect((await save(rejected, both(c.edit, c.note), true)).exit).toBe(0);
      const back = await decided(rejected, "reject");
      const accepted = copied(made, "accept.docx");
      expect((await save(accepted, both(c.edit, c.note), true)).exit).toBe(0);
      const taken = await decided(accepted, "accept");
      // The other author's pending deletion is no change of the session's: both leave it as it was.
      const hers = mainXml(made).match(MARKS) ?? [];
      expect({
        rejected: {
          same: plain(back) === plain(mainXml(made)),
          comments: commentsOf(rejected),
          marks: back.match(MARKS) ?? [],
        },
        accepted: {
          same: plain(taken) === plain(mainXml(direct)),
          comments: commentsOf(accepted),
          marks: taken.match(MARKS) ?? [],
        },
      }).toEqual({
        rejected: { same: true, comments: 1, marks: hers },
        accepted: { same: true, comments: c.stays ? 1 : 0, marks: hers },
      });
    },
  );

  it("on words another author's pending deletion struck, and on words an earlier save struck", async () => {
    const file = wordFile("Corn Row Bakery terms.docx", TERMS);
    const first = await save(file, both(comment("Agreed by", "in spring", "Her cut.")), true);
    expect(first.exit, first.text).toBe(0);
    expect((await save(file, swap("each day before seven "), true)).exit).toBe(0);
    editBody(file, comment("The baker brings", "before seven", "Why no hour?"));
    const second = await runAo(["save", file, "--track"], {});
    expect(second.exit, second.text).toBe(0);
    expect({
      hers: listed(file, "Agreed by").some((l) =>
        l.endsWith(`${onWords("in spring", "Agreed", true)}Her cut.`),
      ),
      ours: listed(file, "The baker brings").some((l) =>
        l.endsWith(`${onWords("each day before seven", "bread", true)}Why no hour?`),
      ),
      herDeletion: mainXml(file).includes('w:author="Tamsin Brask"'),
    }).toEqual({ hers: true, ours: true, herDeletion: true });
  });
});

describe("a comment on words a direct save deletes", () => {
  it("is refused in words that say the save deletes them and how a comment can be kept", async () => {
    const file = wordFile("Corn Row Bakery terms.docx", TERMS);
    const out = await save(
      file,
      both(
        swap(" and on public holidays"),
        comment("The van comes", "and on public holidays", "Out."),
      ),
      false,
    );
    expect(out.exit).toBe(1);
    expect(out.text).toMatch(
      /deletes "and on public holidays".*quote words the line keeps.*tracked/u,
    );
  });
});
