// An editor that empties a line takes the line break after it too, so a ↳ line and the line after it stand as one. The
// save reads the two as the lines they were where one of them stands as it was, and deletes neither the paragraph nor a
// comment; where both changed it writes neither and names the line.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, withComments, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const NOTES = ["Is it twelve?", "Ask the desk.", "Check this."];
const COMMENTS = NOTES.map(
  (t, k) =>
    `<w:comment w:id="${k + 1}" w:author="Ilvara Quennet" w:date="2026-11-03T10:00:00Z" w:initials="IQ"><w:p><w:r><w:t>${t}</w:t></w:r></w:p></w:comment>`,
).join("");
const para = (runs: string): string => `<w:p>${runs}</w:p>`;
const run = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
/** The words with the first `n` comments on them. */
const noted = (t: string, n: number): string => {
  const ids = NOTES.slice(0, n).map((_, k) => k + 1);
  const start = ids.map((i) => `<w:commentRangeStart w:id="${i}"/>`).join("");
  const end = ids.map(
    (i) => `<w:commentRangeEnd w:id="${i}"/><w:r><w:commentReference w:id="${i}"/></w:r>`,
  );
  return `${start}${run(t)}${end.join("")}`;
};
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(run("Oak"))}</w:tc></w:tr></w:tbl>`;

/** A file of a paragraph with `n` comments, then `next` and a last paragraph, opened. */
async function club(n: number, next = para(run("Nobody was sure."))): Promise<string> {
  const body = `${para(noted("The club opened in May.", n))}${next}${para(run("It did."))}`;
  const file = wordFile("Club.docx", body);
  withComments(file, COMMENTS);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  return file;
}

/** Takes the line that holds `words` out as such an editor does, with the line break after it; then `edit`. */
const emptied = (file: string, words: string, edit: (joined: string) => string = (l) => l): void =>
  editBody(file, (ls) => {
    const at = ls.findIndex((l) => l.includes(words));
    return [...ls.slice(0, at - 1), edit(`${ls[at - 1] ?? ""}${ls[at + 1] ?? ""}`), ...ls.slice(at + 2)];
  });

const words = (file: string): string[] =>
  mainXml(file)
    .split("</w:p>")
    .map((p) => [...p.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/gu)].map((m) => m[1]).join(""))
    .filter((t) => t !== "");
const kept = (file: string): (string | undefined)[] =>
  [...mainXml(file).matchAll(/<w:commentReference w:id="(\d+)"/gu)].map((m) => m[1]);
const ALL = ["The club opened in May.", "Nobody was sure.", "It did."];

describe("a line that stands whole after a ↳ line or before one, its line break lost", () => {
  it("keeps the paragraph whose line ran into the ↳ line above it", async () => {
    const file = await club(2);
    emptied(file, "Ask the desk.");
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(saved.text).toContain('thread "Ask the desk." deleted');
    expect(saved.text).toContain("the line break before it was lost");
    expect(saved.text).not.toContain("Not written");
    expect(words(file)).toEqual(ALL);
    expect(kept(file)).toEqual(["1"]);
    expect(bodyLines(file).filter((l) => l.includes("Nobody was sure."))).toHaveLength(1);
  });

  it("keeps the comment whose ↳ line ran into its paragraph's line, and writes no ↳ line as words", async () => {
    const file = await club(2);
    emptied(file, "Is it twelve?", (l) => l.replace("in May.", "in June."));
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(words(file)).toEqual(["The club opened in June.", "Nobody was sure.", "It did."]);
    expect(kept(file)).toEqual(["2"]);
  });

  it("keeps the comment whose ↳ line ran into another one", async () => {
    const file = await club(3);
    emptied(file, "Ask the desk.");
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(saved.text).not.toContain('thread "Check this." deleted');
    expect(words(file)).toEqual(ALL);
    expect(kept(file)).toEqual(["1", "3"]);
  });

  it("keeps the table whose line ran into the ↳ line above it", async () => {
    const file = await club(2, TABLE);
    emptied(file, "Ask the desk.");
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(mainXml(file)).toContain("<w:tbl>");
    expect(kept(file)).toEqual(["1"]);
  });
});

it("keeps a ↳ line as it was where the end's line ran into it, and says nothing was put back", async () => {
  const file = wordFile("Club.docx", `${para(run("It did."))}${para(noted("The club opened in May.", 2))}`);
  withComments(file, COMMENTS);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  emptied(file, "Ask the desk.");
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(saved.text).not.toContain("Not written");
  expect(kept(file)).toEqual(["1"]);
});

describe("a line that ran into a ↳ line, one of the two changed", () => {
  it("saves the change of the paragraph's line", async () => {
    const file = await club(2);
    emptied(file, "Ask the desk.", (l) => l.replace("Nobody was sure.", "Nobody knew."));
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(words(file)).toEqual(["The club opened in May.", "Nobody knew.", "It did."]);
    expect(kept(file)).toEqual(["1"]);
  });

  it("saves the reply's thread and the paragraph where the ↳ line was turned", async () => {
    const file = await club(2);
    emptied(file, "Is it twelve?", (l) => l.replace("↳ comment", "↳ resolved"));
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(words(file)).toEqual(ALL);
    expect(kept(file)).toEqual(["2"]);
    expect(bodyLines(file).join("\n")).toMatch(/↳ resolved #\d by .*: Ask the desk\./u);
  });
});

describe("a line that ran into a ↳ line, both changed", () => {
  /** The paragraph's line on the end of a ↳ line, each with an edit. */
  const both = (l: string): string =>
    l.replace("↳ comment", "↳ resolved").replace("Nobody was sure.", "Nobody knew.");

  it("is named, and neither the paragraph nor a comment under it goes", async () => {
    const file = await club(2);
    emptied(file, "Ask the desk.", both);
    const at = bodyLines(file).findIndex((l) => l.includes("Nobody knew."));
    const id = /\{([0-9a-z]{6})\} Nobody knew/u.exec(bodyLines(file)[at] ?? "")?.[1] ?? "";
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(1);
    expect(saved.text).toContain(`body.md line ${at + 1}: {${id}} stands inside this ↳ line`);
    expect(words(file)).toEqual(ALL);
    expect(kept(file)).toContain("1");
  });

  it("is named where it is the ↳ line, and no comment goes", async () => {
    const file = await club(2);
    emptied(file, "Is it twelve?", (l) =>
      l.replace("in May.  ↳ comment", "in June.  ↳ resolved"),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(1);
    expect(saved.text).toContain("body.md line 1: a ↳ line runs on from this line's words");
    expect(words(file)).toEqual(ALL);
    expect(kept(file)).toContain("2");
  });

  it("holds the save, and saves every line once it is put right", async () => {
    const file = await club(2);
    emptied(file, "Ask the desk.", both);
    editBody(file, (ls) => ls.map((l) => l.replace("It did.", "It did hold.")));
    const saved = await runAo(["save", file], {});
    expect(saved.text).toContain("Not saved: nothing was written to Club.docx");
    expect(words(file)).toEqual(ALL);
    editBody(file, (ls) => ls.flatMap((l) => l.split(/(?=\{[0-9a-z]{6}\} Nobody)/u)));
    const again = await runAo(["save", file], {});
    expect(again.exit, again.text).toBe(0);
    expect(words(file)).toEqual(["The club opened in May.", "Nobody knew.", "It did hold."]);
    expect(kept(file)).toEqual(["1"]);
  });

  it("is named with the lines beside it that cannot be saved, by the numbers the file has", async () => {
    const file = await club(2);
    emptied(file, "Ask the desk.");
    editBody(file, (ls) => ls.map((l) => l.replace("It did.", "It did ⟦picture⟧.")));
    const lines = bodyLines(file);
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(1);
    const at = (w: string): number => lines.findIndex((l) => l.includes(w)) + 1;
    expect(saved.text).toContain(`body.md line ${at("Nobody was sure.")}: {`);
    expect(saved.text).toContain(`body.md line ${at("It did ⟦picture⟧.")}: `);
    expect(words(file)).toEqual(ALL);
  });
});

it("a comment that names another line's anchor in its words is a comment", async () => {
  const file = await club(1);
  const id = /\{([0-9a-z]{6})\} Nobody/u.exec(bodyLines(file).join("\n"))?.[1] ?? "";
  editBody(file, (ls) =>
    ls.flatMap((l) => (l.includes("It did.") ? [l, `  ↳ comment on "did": as {${id}} says`] : [l])),
  );
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(words(file)).toEqual(ALL);
});
