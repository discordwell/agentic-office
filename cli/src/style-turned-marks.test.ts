// A style's bold or italic turned on or off in styles.md is saved where a line of it has a word set the other way by
// hand: the word keeps its own look, and the line shows it wherever it now stands against the style.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const run = (text: string, own = ""): string => `<w:r>${own === "" ? "" : `<w:rPr>${own}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`;

/** A Word file, opened, whose first line, of the style, has "rope" in a run of its own with the properties `own`. */
async function withRope(style: string, own: string): Promise<string> {
  const line = `${run("Count the ")}${run("rope", own)}${run(" now")}`;
  const file = wordFile("Rope.docx", `<w:p><w:pPr><w:pStyle w:val="${style}"/></w:pPr>${line}</w:p><w:p>${run("Ask at the shed.")}</w:p>`);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  return file;
}

/** The first line's words after its anchor, once the style's row in styles.md has `to` for `from`. */
async function turned(file: string, from: string, to: string): Promise<string> {
  const path = `${file}.ao/styles.md`;
  const styles = readFileSync(path, "utf8");
  expect(styles).toContain(from);
  writeFileSync(path, styles.replace(from, to));
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  return readFileSync(`${file}.ao/body.md`, "utf8").split("\n")[0]?.slice(9) ?? "";
}

const HEAD = "Heading 1 · Calibri 16 bold";
const PLAIN = "Heading 1 · Calibri 16";

describe("ao save: a style's bold or italic turned in styles.md", () => {
  it("off, over a word bold by hand: the word stays bold and shows it", async () => {
    const file = await withRope("Heading1", "<w:b/>");
    expect(await turned(file, HEAD, PLAIN)).toBe("# Count the **rope** now");
  });

  it("off, over a word that is not bold by hand: the line has one look", async () => {
    const file = await withRope("Heading1", '<w:b w:val="0"/>');
    expect(await turned(file, HEAD, PLAIN)).toBe("# Count the rope now");
  });

  it("on, over a word that is not italic by hand: the word stays upright", async () => {
    const file = await withRope("Heading1", '<w:i w:val="0"/>');
    expect(await turned(file, HEAD, `${HEAD} italic`)).toBe("[other formatting] # Count the rope now");
    expect(mainXml(file)).toContain('<w:i w:val="0"/>');
  });

  it("on for body text, over a word that is not bold by hand", async () => {
    const file = await withRope("Normal", '<w:b w:val="0"/>');
    expect(await turned(file, "Normal · Calibri 11", "Normal · Calibri 11 bold")).toBe("[other formatting] Count the rope now");
  });
});
