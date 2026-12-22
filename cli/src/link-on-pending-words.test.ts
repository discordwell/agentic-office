// A link put on some words of one's own pending insertion in a later save: no insertion holds a link, so the insertion
// is split around it, and each piece keeps its author and its date, as the words are no change of the later save.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const DATE = "2026-12-01T09:00:00Z";
const p = (runs: string): string => `<w:p>${runs}</w:p>`;
const r = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const BODY = `${p(r("Ferry rules"))}${p(`<w:ins w:id="7" w:author="Agent" w:date="${DATE}">${r("Tickets. Two a day. Buy early.")}</w:ins>`)}${p(r("The ferry leaves at nine."))}`;
const LINKED = "[Two a day](https://ferry.example/fares)";

/** The file with `next` in place of the words "Two a day" of its pending line, saved. */
async function linked(next: string, ...args: string[]): Promise<string> {
  const file = wordFile("Ferry.docx", BODY);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (ls) =>
    ls.map((l) => (l.includes("↳") ? l : l.replace("Two a day", next))),
  );
  const saved = await runAo(["save", file, ...args], {});
  expect(saved.exit, saved.text).toBe(0);
  return file;
}
async function decide(file: string, verb: "accept" | "reject"): Promise<void> {
  editBody(file, (ls) =>
    ls.map((l) => l.replace(/^(\s*↳ your) pending (?!: all)/u, `$1 ${verb} `)),
  );
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
}
const paragraphs = (file: string): string[] =>
  [...mainXml(file).matchAll(/<w:p[ >](?:(?!<\/w:p>)[\s\S])*<\/w:p>/gu)].map((m) => m[0]);
const words = (xml: string): string => xml.replace(/<[^>]*>/gu, "");
/** Each insertion of the file: its author, its date and its words, and whether it stands in a link. */
const insertions = (file: string): string[] =>
  [...mainXml(file).matchAll(/(<w:hyperlink [^>]*>)?<w:ins ([^>]*)>([\s\S]*?)<\/w:ins>/gu)].map(
    ([, link, tag = "", held = ""]) => {
      const [author, date] = ["author", "date"].map(
        (k) => new RegExp(`w:${k}="([^"]*)"`, "u").exec(tag)?.[1],
      );
      return `${author} ${date} ${link === undefined ? "" : "link "}"${words(held)}"`;
    },
  );

describe("a link put on words of one's own pending insertion in a later save", () => {
  it.each([
    ["tracked", ["--track"]],
    ["directly", []],
  ])("%s, splits it into pieces of its author and date", async (_, args) => {
    const file = await linked(LINKED, ...args);
    expect(insertions(file)).toEqual([
      `Agent ${DATE} "Tickets. "`,
      `Agent ${DATE} link "Two a day"`,
      `Agent ${DATE} ". Buy early."`,
    ]);
    expect(bodyLines(file).join("\n")).toContain(`Tickets. <u>${LINKED}</u>. Buy early.`);
  });

  it("goes with a word typed in the linked words by the same save", async () => {
    const file = await linked("[Two trips a day](https://ferry.example/fares)", "--track");
    expect(insertions(file)).toEqual([
      `Agent ${DATE} "Tickets. "`,
      `Agent ${DATE} link "Two trips a day"`,
      `Agent ${DATE} ". Buy early."`,
    ]);
  });

  it("stays on the words after Accept", async () => {
    const file = await linked(LINKED, "--track");
    await decide(file, "accept");
    expect(mainXml(file)).not.toContain("<w:ins ");
    expect(bodyLines(file).join("\n")).toContain(`Tickets. <u>${LINKED}</u>. Buy early.`);
  });

  it("goes with the words after Reject", async () => {
    const file = await linked(LINKED, "--track");
    await decide(file, "reject");
    expect(paragraphs(file).map(words)).toEqual(["Ferry rules", "", "The ferry leaves at nine."]);
    expect(mainXml(file)).not.toContain("<w:hyperlink ");
  });
});
