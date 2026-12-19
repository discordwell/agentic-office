// A comment ao set aside a change in is a person's once she edits its words or resolves it, as she can in Word: taking
// another side of the same words keeps it in the file, and the receipt says it was kept and why; its own ↳ line no
// longer names the edit that makes it a change.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import {
  DEFAULT_LIMITS,
  openPackage,
  partXml,
  replaceParts,
  savePackage,
} from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { bodyLines, removeCopies } from "./testing/files.ts";
import { del, ins, marks, p, r, turn, undated } from "./testing/pond.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const ODHRAN = 'w:author="Odhran Kitto" w:date="2025-08-14T10:00:00Z"';
const SENARA = 'w:author="Senara Jewell" w:date="2025-09-03T15:30:00Z"';
const HIS = 'Odhran Kitto suggested: replace "12" with "14"';

/** The file on disk with one part's text passed through `edit`, as another program saves it. */
function editPart(file: string, part: string, edit: (xml: string) => string): void {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const read = partXml(opened.doc, part as PartName);
  const r2 = replaceParts(opened.doc, [{ part: part as PartName, text: edit(read?.ok === true ? read.xml.text : "") }]);
  if (!r2.ok) throw new Error(r2.refusal.detail);
  writeFileSync(file, savePackage(r2.doc));
}

/** The fare's line with Odhran's and Senara's changes of "12", both set aside in comments by a save. */
async function bothAside(): Promise<string> {
  const fare = p(r("The ferry fare is "), del(11, ODHRAN, "12"), ins(12, ODHRAN, "14"), ins(13, SENARA, "13"), r(" pence."));
  const file = wordFile("Fares.docx", [fare, p(r("The last boat leaves at dusk."))].join(""));
  expect((await runAo(["open", file], {})).exit).toBe(0);
  turn(file, (l) => /↳ pending \w+ by (Odhran Kitto|Senara Jewell),/u.test(l), "pending", "comment");
  const s = await runAo(["save", file], {});
  expect(s.exit, s.text).toBe(0);
  expect(undated(file)).toContain(`Agent: ${HIS}`);
  return file;
}

/** The w14:paraId of the comment whose words hold `words`. */
const paraOf = (file: string, words: string): string => {
  const xml = mainXml(file, "/word/comments.xml");
  const c = [...xml.matchAll(/<w:comment\b[\s\S]*?<\/w:comment>/gu)].find((m) => m[0].includes(words))?.[0] ?? "";
  return /w14:paraId="([0-9A-F]+)"/iu.exec(c)?.[1] ?? "";
};

/** Senara's set-aside turned into her change, in a fresh layout of the file another program saved. */
async function takeSenara(file: string): Promise<string> {
  expect((await runAo(["open", file], {})).exit).toBe(0);
  turn(file, (l) => l.includes("to make it Senara Jewell's change"), "comment", "pending");
  const s = await runAo(["save", file], {});
  expect(s.exit, s.text).toBe(0);
  expect(marks(mainXml(file))).toEqual([
    'del Senara Jewell 2025-09-03T15:30:00Z "12"',
    'ins Senara Jewell 2025-09-03T15:30:00Z "13"',
  ]);
  return s.text;
}

describe("a set-aside comment a person has made her own", () => {
  it("is kept when another side of its words is taken, edited, and the receipt says why", async () => {
    const file = await bothAside();
    editPart(file, "/word/comments.xml", (xml) => xml.replace(/with (&quot;|")14(&quot;|")/u, "with $115$2"));
    const edited = 'Odhran Kitto suggested: replace "12" with "15"';
    const said = await takeSenara(file);
    expect(undated(file)).toEqual([`Agent: ${edited}`]);
    expect(said).toContain(`Kept, as a person edited it after it was set aside: the comment that reads ${edited}.`);
    expect(said).not.toContain("Deleted");
    expect(bodyLines(file).filter((l) => l.includes("Odhran Kitto suggested"))).toEqual([
      `  ↳ comment #1 by Agent on "13": ${edited}`,
    ]);
  });

  it("is not turned into the change ao set aside in it once edited, so no one's change is written with her words", async () => {
    const file = await bothAside();
    editPart(file, "/word/comments.xml", (xml) => xml.replace(/with (&quot;|")14(&quot;|")/u, "with $115$2"));
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const line = bodyLines(file).find((l) => l.includes("Odhran Kitto suggested")) ?? "";
    expect(line).toBe('  ↳ comment #1 by Agent on "12": Odhran Kitto suggested: replace "12" with "15"');
    turn(file, (l) => l === line, "comment", "pending");
    const before = mainXml(file);
    const s = await runAo(["save", file], {});
    expect(s.exit, s.text).toBe(1);
    expect(s.text).toContain("was edited after ao set it aside, so it is a person's own and does not turn into one");
    expect(mainXml(file)).toBe(before);
  });

  it("is kept when another side of its words is taken, resolved, and the receipt says why", async () => {
    const file = await bothAside();
    const para = paraOf(file, "Odhran Kitto suggested");
    editPart(file, "/word/commentsExtended.xml", (xml) =>
      xml.replace(new RegExp(`(w15:paraId="${para}"[^>]*?)w15:done="0"`, "u"), '$1w15:done="1"'),
    );
    const said = await takeSenara(file);
    expect(undated(file)).toEqual([`Agent: ${HIS}`]);
    expect(said).toContain(`Kept, as a person resolved it: the comment that reads ${HIS}.`);
    expect(said).not.toContain("Deleted");
    expect(bodyLines(file).filter((l) => l.includes("Odhran Kitto suggested"))).toEqual([
      `  ↳ resolved #1 by Agent on "13": ${HIS}`,
    ]);
  });
});
