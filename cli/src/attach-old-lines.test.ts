// A ↳ line typed in place of the document's is one of those only where its number or its words say so, or the change
// it says is the one a comment holds: which of them it stands in place of says nothing, and a save that went by that
// deleted the comment the line was about and put back two others.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { withComments, wordFile } from "./testing/word.ts";
import { noteRef, wordMadeFile } from "./testing/word-notes.ts";

afterEach(removeCopies);

const DAY = "2026-10-12";
const r = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const mark = (tag: "del" | "ins", id: number, t: string): string =>
  `<w:${tag} w:id="${id}" w:author="Isolde Varnham" w:date="${DAY}T09:00:00Z"><w:r><w:${tag === "del" ? "delText" : "t"} xml:space="preserve">${t}</w:${tag === "del" ? "delText" : "t"}></w:r></w:${tag}>`;
const said = (id: number, t: string): string =>
  `<w:comment w:id="${id}" w:author="Tobin Oakhurst" w:date="${DAY}T10:00:00Z"><w:p>${r(t)}</w:p></w:comment>`;
const OPEN = [0, 1].map((id) => `<w:commentRangeStart w:id="${id}"/>`).join("");
const SHUT = [0, 1]
  .map((id) => `<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`)
  .join("");

/** A slipway fee Isolde changed from 40 to 45, her change set aside in a comment below two of Tobin's. */
async function asideBelowTwo(): Promise<string> {
  const fee = `<w:p>${OPEN}${r("The slipway")}${SHUT}${r(" costs ")}${mark("del", 11, "40")}${mark("ins", 12, "45")}${r(" a week.")}</w:p>`;
  const file = wordFile("Slipway.docx", fee);
  withComments(file, said(0, "Which slipway?") + said(1, "Ask the treasurer."));
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (ls) =>
    ls.map((l) => l.replace("↳ pending deletion by Isolde", "↳ comment deletion by Isolde")),
  );
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  return file;
}

const under = (file: string): string[] => bodyLines(file).filter((l) => l.includes("↳"));
const HERS = `Isolde Varnham suggested: replace "40" with "45"`;
const typed = (kind: string, t: string): string =>
  `  ↳ pending ${kind} by Isolde Varnham, ${DAY}: "${t}"`;

/** The document's ↳ lines taken out and these written in their place. */
const inPlace = (file: string, lines: readonly string[]): void =>
  editBody(file, (ls) => {
    const at = ls.findIndex((l) => l.includes("↳"));
    const rest = ls.filter((l) => !l.includes("↳"));
    return [...rest.slice(0, at), ...lines, ...rest.slice(at)];
  });

describe("a ↳ line typed in place of the document's", () => {
  it("keeps the comment whose change it says, and deletes the ones it does not name", async () => {
    const file = await asideBelowTwo();
    expect(under(file)).toHaveLength(3);
    inPlace(file, [typed("deletion", "40"), typed("insertion", "45")]);
    const saved = await runAo(["save", file], {});
    expect(under(file)).toHaveLength(1);
    expect(under(file)[0]).toContain(HERS);
    expect(saved.text).toContain('thread "Which slipway?" deleted');
    expect(saved.text).toContain('thread "Ask the treasurer." deleted');
  });

  it("is answered with the kept comment as the folder now numbers it, and how such a change is made", async () => {
    const file = await asideBelowTwo();
    inPlace(file, [typed("deletion", "40"), typed("insertion", "45")]);
    const saved = await runAo(["save", file], {});
    const at = bodyLines(file).findIndex((l) => l.includes(HERS)) + 1;
    expect(saved.text).toContain(
      `- body.md line ${at}: a save puts back a ↳ line you remove or change, so the document keeps ${under(file)[0]?.trim()}.`,
    );
    expect(saved.text).not.toContain("#3");
    expect(saved.text).toContain(
      'a "pending" ↳ line lists a tracked change and makes none: to make the change, edit the words of the line it is about in a tracked save.',
    );
  });

  it("is the one whose number it keeps, wherever it stands", async () => {
    const file = await asideBelowTwo();
    inPlace(file, ['  ↳ comment #2 by Tobin Oakhurst on "The slipway": Ask the harbour office.']);
    const saved = await runAo(["save", file], {});
    expect(under(file)).toEqual(['  ↳ comment #1 by Tobin Oakhurst on "The slipway": Ask the treasurer.']);
    expect(saved.text).toContain('your line has "harbour office." where the document has "treasurer."');
  });

  it("is none of them where it names none, and each of them is deleted as asked", async () => {
    const file = await asideBelowTwo();
    inPlace(file, [typed("deletion", "a week")]);
    const saved = await runAo(["save", file], {});
    expect(under(file)).toEqual([]);
    expect(saved.text).toContain('this ↳ line is not saved, as a "pending" ↳ line lists a tracked change');
  });

  it("is in the document still where its line stands in another file", async () => {
    const file = wordMadeFile("Slipway.docx", `<w:p>${OPEN}${r("The slipway")}${SHUT}${noteRef("footnote", 1)}</w:p>`, { footnotes: ["Set in May."] });
    withComments(file, said(0, "Which slipway?") + said(1, "Ask the treasurer."));
    await runAo(["open", file], {});
    const notes = join(`${file}.ao`, "notes.md");
    writeFileSync(notes, `${readFileSync(notes, "utf8").trimEnd()}\n${under(file)[1] ?? ""}\n`);
    editBody(file, (ls) => ls.filter((l) => !l.includes("Ask the treasurer.")));
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(1);
    expect(under(file).join("\n")).toContain("Ask the treasurer.");
  });
});
