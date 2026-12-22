// A sentence reworded, tracked, over words another author's pending change made is struck as one run and typed as one,
// so whichever author's changes are accepted or rejected each reads as its author wrote it, where the two were woven
// together round every word they shared; a word or two changed there stays a small change.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const FIRST = "Each plot is watered twice a week from the lower tank, and nobody runs a hose after dusk.";
const THEIRS = "The committee waters every plot itself, unless a holder asks by letter to do it with a hose.";
const LAST = "Tools go back in the shed.";
const plots = (): string =>
  wordFile("Plot rules.docx", [FIRST, LAST].map((t) => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`).join(""));

/** A save by `author` after `from` became `to` in the body's lines. */
async function by(file: string, author: string, from: string, to: string): Promise<void> {
  editBody(file, (ls) => ls.map((l) => (l.includes("↳") ? l : l.replace(from, to))));
  const saved = await runAo(["save", file, "--track", "--author", author], {});
  expect(saved.exit, saved.text).toBe(0);
}
/** The first paragraph's markup, of its text and its pending changes alone. */
const marked = (file: string): string =>
  (/<w:p>.*?<\/w:p>/su.exec(mainXml(file))?.[0] ?? "")
    .replace(/<w:(ins|del) [^>]*w:author="(\w)[^>]*>/gu, "<$1 $2>")
    .replace(/<(?!\/?(?:ins|del)|\/w:(?:ins|del)>)[^>]*>/gu, "")
    .replace(/<\/w:(ins|del)>/gu, "</$1>");
/** The first paragraph once each author's changes, by the first letter of the name, are accepted or rejected. */
function read(file: string, accepted: string): string {
  let xml = marked(file);
  for (const kind of ["del", "ins"])
    for (;;) {
      const next = xml.replace(
        new RegExp(`<${kind} (\\w)>((?:(?!<(?:ins|del) |</(?:ins|del)>).)*)</${kind}>`, "gu"),
        (_, who: string, text: string) => (accepted.includes(who) === (kind === "ins") ? text : ""),
      );
      if (next === xml) break;
      xml = next;
    }
  return xml;
}
const changesBy = (file: string, who: string): number => marked(file).split(` ${who}>`).length - 1;

describe("a rewording over another author's pending change", () => {
  it("is one struck run and one typed run, and each reader's choice leaves whole sentences", async () => {
    const file = plots();
    await runAo(["open", file, "--track"], {});
    await by(file, "Odo Pelt", FIRST, THEIRS);
    await by(file, "Wenna Coyle", THEIRS, FIRST);
    expect(changesBy(file, "W")).toBe(2);
    expect(read(file, "OW")).toBe(FIRST);
    expect(read(file, "O")).toBe(THEIRS);
    expect(read(file, "")).toBe(FIRST);
  });

  it("is so over a sentence of which the other author changed some words", async () => {
    const file = plots();
    await runAo(["open", file, "--track"], {});
    await by(file, "Odo Pelt", "twice a week from the lower", "daily from the upper");
    const now = "Each plot is watered daily from the upper tank, and nobody runs a hose after dusk.";
    const new_ = "Holders carry water in cans, never by hose, and only while the sun is low.";
    await by(file, "Wenna Coyle", now, new_);
    expect(marked(file).split("<ins W>")).toHaveLength(2);
    expect(read(file, "OW")).toBe(new_);
    expect(read(file, "O")).toBe(now);
  });

  it("stays small where a word or two change", async () => {
    const file = plots();
    await runAo(["open", file, "--track"], {});
    await by(file, "Odo Pelt", FIRST, THEIRS);
    await by(file, "Wenna Coyle", "by letter", "in person");
    expect(marked(file)).toContain("<del W>by letter</del>");
    expect(marked(file)).toContain("<ins W>in person</ins>");
    expect(changesBy(file, "W")).toBe(2);
  });
});
