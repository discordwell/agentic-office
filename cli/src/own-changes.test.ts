// The agent's pending changes are its own to write over, as Word treats a change under your user name: a later save,
// even on a folder closed and opened again, nests no deletion in an earlier save's unaccepted insertion, which a reader
// that cannot nest them shows as both figures run together.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import {
  DEFAULT_LIMITS,
  mainDocumentPart,
  openPackage,
  partXml,
  replaceParts,
  savePackage,
} from "@agentic-office/service/core";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const LINE = '<w:p><w:r><w:t xml:space="preserve">The fee is 40.00 a day.</w:t></w:r></w:p>';
const AS_ANN = ["--track", "--author", "Ann Lee"];

/** The body's words with every change accepted, or every one rejected: a change inside another goes with it. */
function reading(xml: string, choice: "accept" | "reject"): string {
  const gone = choice === "accept" ? "del" : "ins";
  const body = xml
    .replace(/<w:(ins|del)\b[^>]*\/>/gu, "")
    .replace(new RegExp(`<w:${gone}\\b[^>]*>[\\s\\S]*?</w:${gone}>`, "gu"), "");
  const text =
    choice === "accept" ? /<w:t\b[^>]*>([^<]*)</gu : /<w:(?:t|delText)\b[^>]*>([^<]*)</gu;
  return [...body.matchAll(text)].map((m) => m[1]).join("");
}

const count = (xml: string, tag: string): number =>
  (xml.match(new RegExp(`<w:${tag}\\b[^>]*[^/]>`, "gu")) ?? []).length;

/** The file's tracked changes dated a day earlier: a save made in an earlier session, whose date no stamp holds. */
function backdated(file: string): void {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const part = mainDocumentPart(opened.doc);
  const read = partXml(opened.doc, part);
  const text = read?.ok === true ? read.xml.text : "";
  const r = replaceParts(opened.doc, [
    { part, text: text.replace(/w:date="[^"]*"/gu, 'w:date="2026-10-01T00:00:00Z"') },
  ]);
  if (!r.ok) throw new Error(r.refusal.detail);
  writeFileSync(file, savePackage(r.doc));
}

async function saved(file: string, from: string, to: string): Promise<void> {
  await runAo(["open", file], {});
  // The words' line only: its ↳ lines, which name the pending changes, stay as the folder wrote them.
  editBody(file, (lines) =>
    lines.map((l) => (l.trimStart().startsWith("↳") ? l : l.replace(from, to))),
  );
  const out = await runAo(["save", file, ...AS_ANN], {});
  expect({ exit: out.exit, text: out.text }).toMatchObject({ exit: 0 });
  // Opened with no --author, the folder names Ann's changes as hers; the save, as Ann, reads those lines as untouched.
  expect(out.text).not.toContain("puts back");
  const closed = await runAo(["close", file], {});
  expect({ exit: closed.exit, text: closed.text }).toMatchObject({ exit: 0 });
}

describe("own changes", () => {
  it("a later save writes over the agent's own unaccepted insertion, so one change runs from the first words to the last", async () => {
    const file = wordFile("Fees.docx", LINE);
    await saved(file, "40.00", "42.00");
    backdated(file);
    await saved(file, "42.00", "43.50");
    const xml = mainXml(file);
    expect({ deletions: count(xml, "del"), insertions: count(xml, "ins") }).toEqual({
      deletions: 1,
      insertions: 1,
    });
    expect(reading(xml, "accept")).toBe("The fee is 43.50 a day.");
    expect(reading(xml, "reject")).toBe("The fee is 40.00 a day.");
  });

  it("taking back the agent's own earlier deletion puts its words back with no change left", async () => {
    const file = wordFile("Fees.docx", LINE);
    await saved(file, " a day", "");
    backdated(file);
    await runAo(["open", file], {});
    editBody(file, (lines) => lines.map((l) => l.replace("pending deletion", "reject deletion")));
    const out = await runAo(["save", file, ...AS_ANN], {});
    expect({ exit: out.exit, text: out.text }).toMatchObject({ exit: 0 });
    const xml = mainXml(file);
    expect({ deletions: count(xml, "del"), insertions: count(xml, "ins") }).toEqual({
      deletions: 0,
      insertions: 0,
    });
    expect(reading(xml, "accept")).toBe("The fee is 40.00 a day.");
  });

  it("typing back the words of the agent's own earlier deletion takes the deletion back, with no insertion", async () => {
    const file = wordFile("Fees.docx", LINE);
    await saved(file, " a day", "");
    backdated(file);
    await saved(file, "40.00.", "40.00 a day.");
    const xml = mainXml(file);
    expect({ deletions: count(xml, "del"), insertions: count(xml, "ins") }).toEqual({
      deletions: 0,
      insertions: 0,
    });
    expect(reading(xml, "accept")).toBe("The fee is 40.00 a day.");
  });
});
