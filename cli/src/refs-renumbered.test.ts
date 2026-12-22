// A save that changes numbers writes the new one into each live cross-reference to it, in the form the reference
// shows it: in full, "5.1(b)", alone, "(b)", with "above" or "below" after it, after a clause was put in, moved or
// taken out, in a footnote too. A reference that shows the number typed in a heading shows it as it is typed now.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, removeCopies } from "./testing/files.ts";
import { fld, para, run } from "./testing/toc.ts";
import { level, noteRef, partText, wordMadeFile } from "./testing/word-notes.ts";
import { mainXml, withStyles } from "./testing/word.ts";

afterEach(removeCopies);

const LEVELS = [
  ["HutHead", "decimal", "%1."],
  ["HutText", "decimal", "%1.%2"],
  ["HutItem", "lowerLetter", "(%3)"],
] as const;
const lvl = ([id, fmt, text]: (typeof LEVELS)[number], k: number): string =>
  `<w:lvl w:ilvl="${k}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:pStyle w:val="${id}"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/></w:lvl>`;
const style = (id: string, k: number): string =>
  `<w:style w:type="paragraph" w:customStyle="1" w:styleId="${id}"><w:name w:val="${id.replace(/(?<=[a-z])(?=[A-Z])/u, " ")}"/><w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:ilvl w:val="${k}"/><w:numId w:val="7"/></w:numPr></w:pPr></w:style>`;

let marks = 0;
/** These runs, or words, between the ends of a bookmark. */
const marked = (name: string, words: string): string => {
  marks += 1;
  return `<w:bookmarkStart w:id="${marks}" w:name="${name}"/>${run(words)}<w:bookmarkEnd w:id="${marks}"/>`;
};
const ref = (code: string, shown: string): string =>
  `${fld("begin")}<w:r><w:instrText xml:space="preserve"> REF ${code} \\h </w:instrText></w:r>${fld("separate")}${run(shown)}${fld("end")}`;
const line = (runs: string, id = "Normal"): string =>
  `<w:p><w:pPr><w:pStyle w:val="${id}"/></w:pPr>${runs}</w:p>`;

/** Rules of a mountain hut: 1. Beds, 2. Fires, 3. Keys, 4. Bills, and what refers to them. */
function hutRules(): string {
  const file = wordMadeFile(
    "Hut rules.docx",
    [
      para("Beds", "HutHead"),
      line(
        `${run("A bed is paid for as ")}${ref("_Ref4 \\r", "4")}${run(" says; late, as ")}${ref("_Ref412 \\w", "4.1(b)")}${run(" says.")}`,
        "HutText",
      ),
      line(`${run("Keys: clause ")}${ref("_Ref3 \\r \\p", "3 below")}${run(".")}`, "HutText"),
      para("Fires", "HutHead"),
      para("No fire is left alone.", "HutText"),
      line(marked("_Ref3", "Keys"), "HutHead"),
      para("A lost key is told to the keeper.", "HutText"),
      line(marked("_Ref4", "Bills"), "HutHead"),
      para("A bill is paid:", "HutText"),
      para("on leaving; or", "HutItem"),
      line(marked("_Ref412", "by post."), "HutItem"),
      line(`${run("A lost key is paid for as ")}${ref("_Ref4 \\n", "4")}${run(" says.")}`, "HutText"),
      line(`${run("Paragraph ")}${ref("_Ref412 \\n", "(b)")}${run(" costs more, and clause ")}${ref("_Ref3 \\r \\p", "3 above")}${run(" stands.")}`, "HutText"),
    ].join(""),
    {
      numbering: {
        abstracts: `<w:abstractNum w:abstractNumId="7"><w:multiLevelType w:val="multilevel"/>${LEVELS.map(lvl).join("")}</w:abstractNum>`,
        nums: '<w:num w:numId="7"><w:abstractNumId w:val="7"/></w:num>',
      },
    },
  );
  withStyles(file, LEVELS.map(([id], k) => style(id, k)).join(""));
  return file;
}

/** What each reference of the body shows, in reading order. */
const refsOf = (file: string): string[] =>
  bodyLines(file)
    .filter((l) => !/^\s*↳/u.test(l))
    .flatMap((l) => [...l.matchAll(/⟦field REF[^"⟧]*: "([^"]*)"⟧/gu)].map((m) => m[1] ?? ""));

async function saved(file: string, edit: (lines: string[]) => string[], ...args: string[]): Promise<string> {
  await runAo(["open", file, ...args], {});
  editBody(file, edit);
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  return out.text;
}

describe("a save that changes numbers", () => {
  for (const args of [[], ["--track"]])
    it(`writes them into the references as each shows them${args.length > 0 ? ", tracked" : ""}`, async () => {
      const file = hutRules();
      expect((await runAo(["open", file], {})).exit).toBe(0);
      expect(refsOf(file)).toEqual(["4", "4.1(b)", "3 below", "4", "(b)", "3 above"]);
      const like = bodyLines(file).find((l) => l.endsWith("Fires")) ?? "";
      const text = bodyLines(file).find((l) => l.endsWith("No fire is left alone.")) ?? "";
      const bare = (l: string): string => l.replace(/^\{\w+\} /u, "").replace(/⟨[^⟩]*⟩ /u, "");
      const added = [bare(like).replace("Fires", "Boots"), bare(text).replace("No fire is left alone.", "Boots stay in the porch.")];
      await saved(file, inserted("No fire is left alone.", ...added), ...args);
      expect(refsOf(file)).toEqual(["5", "5.1(b)", "4 below", "5", "(b)", "4 above"]);
      expect(mainXml(file).match(/REF _Ref/gu)).toHaveLength(6);
    });

  it('follows a clause that moves, its "above" and "below" with it', async () => {
    const file = hutRules();
    await saved(file, (lines) => {
      const clause = lines.splice(lines.findIndex((l) => l.endsWith("Keys")), 2);
      return [...clause, ...lines];
    });
    expect(refsOf(file)).toEqual(["4", "4.1(b)", "1 above", "4", "(b)", "1 above"]);
  });

  it("follows the clauses a tracked move shifts", async () => {
    const file = hutRules();
    const shift = (lines: string[]): string[] => {
      const clause = lines.splice(lines.findIndex((l) => l.endsWith("Fires")), 2);
      const at = lines.findIndex((l) => l.endsWith("Bills"));
      return [...lines.slice(0, at), ...clause, ...lines.slice(at)];
    };
    await saved(file, shift, "--track");
    expect(refsOf(file)).toEqual(["4", "4.1(b)", "2 below", "4", "(b)", "2 above"]);
  });

  it("says of a line it changed too that its words changed, not that its reference went", async () => {
    const file = hutRules();
    const text = await saved(file, (lines) => {
      const at = lines.findIndex((l) => l.endsWith("Fires"));
      const heading = (lines[at] ?? "").replace(/^\{\w+\} /u, "").replace("Fires", "Boots");
      const now = lines.map((l) => l.replace("A lost key is paid for", "A key lost is paid for"));
      return now.toSpliced(at, 0, heading);
    });
    expect(refsOf(file)[3]).toBe("5");
    expect(text).toContain("A key lost");
    expect(text).not.toContain("deleted ⟦");
  });

  for (const [how, words, args] of [
    ["", "Keys", []],
    [", its words changed", "On keys", []],
    [", tracked", "Keys", ["--track"]],
    [", its words changed, tracked", "On keys", ["--track"]],
  ] as const)
    it(`moves a clause that holds a reference, and the reference with it${how}`, async () => {
      const file = hutRules();
      const text = await saved(
        file,
        (lines) => {
          const at = lines.findIndex((l) => l.includes("Keys: clause "));
          const [held = ""] = lines.splice(at, 1);
          const after = lines.findIndex((l) => l.endsWith("told to the keeper.")) + 1;
          return lines.toSpliced(after, 0, held.replace("Keys: clause", `${words}: clause`));
        },
        ...args,
      );
      expect(text).toContain("moved");
      expect(refsOf(file)).toEqual(["4", "4.1(b)", "3 above", "4", "(b)", "3 above"]);
      const now = bodyLines(file).find((l) => l.includes(`⟩ ${words}: clause `));
      expect(now).toContain(`⟨3.2⟩ ${words}: clause ⟦field REF`);
    });

  it("writes them into a line that an earlier save added, whoever tracked it", async () => {
    const file = hutRules();
    const copyOf = (line: string): string => line.replace(/^\{\w+\} /u, "");
    await saved(
      file,
      (lines) => {
        const at = lines.findIndex((l) => l.includes("Paragraph "));
        return lines.toSpliced(at + 1, 0, copyOf(lines[at] ?? ""));
      },
      "--track",
    );
    expect(refsOf(file).slice(-2)).toEqual(["(b)", "3 above"]);
    await saved(
      file,
      (lines) => {
        const at = lines.findIndex((l) => l.endsWith("Fires"));
        return lines.toSpliced(at, 0, copyOf(lines[at] ?? "").replace("Fires", "Boots"));
      },
      "--track",
      "--author",
      "Second Warden",
    );
    const all = ["5", "5.1(b)", "4 below", "5", "(b)", "4 above", "(b)", "4 above"];
    expect(refsOf(file)).toEqual(all);
  });

  it("writes them into a footnote's reference too", async () => {
    const file = wordMadeFile(
      "Hut rules.docx",
      [
        line(`${run("Bills are paid in cash.")}${noteRef("footnote", 1)}`),
        `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="7"/></w:numPr></w:pPr>${run("Beds")}</w:p>`,
        `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="7"/></w:numPr></w:pPr>${marked("_Ref2", "Bills")}</w:p>`,
      ].join(""),
      {
        footnotes: [`See clause </w:t></w:r>${ref("_Ref2 \\r", "2")}<w:r><w:t>.`],
        numbering: {
          abstracts: `<w:abstractNum w:abstractNumId="7"><w:multiLevelType w:val="singleLevel"/>${level(0, "%1.", 720, 360)}</w:abstractNum>`,
          nums: '<w:num w:numId="7"><w:abstractNumId w:val="7"/></w:num>',
        },
      },
    );
    await saved(file, (lines) => {
      const at = lines.findIndex((l) => l.endsWith("Beds"));
      const added = (lines[at] ?? "").replace(/^\{\w+\} /u, "").replace("⟨1.⟩ Beds", "Fires");
      return [...lines.slice(0, at + 1), added, ...lines.slice(at + 1)];
    });
    const notes = partText(file, "/word/footnotes.xml").replace(/<w:del [\s\S]*?<\/w:del>/gu, "");
    expect(notes).toMatch(/w:fldCharType="separate"\/><\/w:r><w:r><w:t(?: [^>]*)?>3<\/w:t>/u);
  });

  it("writes a number typed in a heading as it is typed now", async () => {
    const file = wordMadeFile(
      "Hut rules.docx",
      [
        para("1. Beds", "Heading1"),
        line(`${run("Bills are in clause ")}${ref("_Ref2", "2")}${run(".")}`),
        line(`${marked("_Ref2", "2")}${run(". Bills")}`, "Heading1"),
        para("A bill is paid on leaving."),
      ].join(""),
      {},
    );
    await saved(file, (lines) => {
      const at = lines.findIndex((l) => l.endsWith("2. Bills"));
      const heading = (lines[at] ?? "").replace("2. Bills", "3. Bills");
      return [...lines.slice(0, at), "# 2. Fires", "No fire is left alone.", heading, ...lines.slice(at + 1)];
    });
    expect(refsOf(file)).toEqual(["3"]);
  });
});
