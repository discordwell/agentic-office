// A change set aside, then the file saved by another tool that drops part of what ao keeps of it, turns back as the
// reviewer's change. Dropped comment durableIds (commentsIds.xml and commentsExtensible.xml): the set-aside is found
// by its comment's paraId, its note shown, and the change keeps the reviewer's own date. The set-aside part dropped:
// the save's own comment in ao's words is still taken, dated as the comment, the only date the file keeps.
import { readFileSync, writeFileSync } from "node:fs";
import {
  CONTENT_TYPES_PART,
  DEFAULT_LIMITS,
  mainDocumentPart,
  openPackage,
  packageParts,
  partXml,
  replaceParts,
  savePackage,
  withoutParts,
} from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, removeCopies } from "./testing/files.ts";
import { comments, del, ins, marks, p, r, turn } from "./testing/pond.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const TEGWIN = 'w:author="Tegwin Sarre" w:date="2025-02-14T08:30:00Z"';

/** The file rewritten without the parts whose names end so, and the relationships and overrides that name them. */
function dropped(file: string, ends: readonly string[]): void {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const doc = opened.doc;
  const names = packageParts(doc)
    .map((x) => x.name)
    .filter((n) => ends.some((e) => n.endsWith(e)));
  const main = mainDocumentPart(doc);
  const rels = `${main.slice(0, main.lastIndexOf("/"))}/_rels/document.xml.rels` as PartName;
  const text = (part: PartName): string => {
    const read = partXml(doc, part);
    return read?.ok === true ? read.xml.text : "";
  };
  const naming = (el: string): boolean => names.some((n) => el.includes(n.slice(n.lastIndexOf("/") + 1)));
  const without = (part: PartName, tag: string): string =>
    text(part).replace(new RegExp(`<${tag}\\b[^>]*/>`, "gu"), (el) => (naming(el) ? "" : el));
  const edited = replaceParts(doc, [
    { part: rels, text: without(rels, "Relationship") },
    { part: CONTENT_TYPES_PART, text: without(CONTENT_TYPES_PART, "Override") },
  ]);
  if (!edited.ok) throw new Error(edited.refusal.detail);
  const out = withoutParts(edited.doc, names);
  if (!out.ok) throw new Error(out.refusal.detail);
  writeFileSync(file, savePackage(out.doc));
}

/** Tegwin's pending replacement of "30" with "35" set aside, the folder closed, the file saved by another tool. */
async function asideThenDropped(ends: readonly string[]): Promise<string> {
  const file = wordFile(
    "Slipway.docx",
    p(r("The slipway fee is "), del(11, TEGWIN, "30"), ins(12, TEGWIN, "35"), r(" shillings.")) +
      p(r("Hulls are hauled out in autumn.")),
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  turn(file, (l) => l.includes("↳ pending deletion by Tegwin Sarre"), "pending", "comment");
  expect((await runAo(["save", file], {})).exit).toBe(0);
  expect((await runAo(["close", file], {})).exit).toBe(0);
  dropped(file, ends);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  return file;
}

const IDS = ["/commentsIds.xml", "/commentsExtensible.xml"];
const PART = ["/item1.xml", "/itemProps1.xml", "/item1.xml.rels"];
const note = (l: string): boolean => l.includes("(turn \"comment\" into \"pending\" to make it Tegwin Sarre's change)");

describe("a set-aside whose comments' durableIds another tool dropped", () => {
  it("shows its note, and turned back is Tegwin's change under his own date", async () => {
    const file = await asideThenDropped(IDS);
    expect(mainXml(file, "/word/commentsIds.xml")).toBe("");
    expect(bodyLines(file).filter(note)).toHaveLength(1);
    turn(file, (l) => l.includes("↳ comment #1 by Agent"), "comment", "pending");
    const back = await runAo(["save", file], {});
    expect(back.exit, back.text).toBe(0);
    expect(back.text).toContain('"30" reads "35", pending under Tegwin Sarre, 2025-02-14.');
    expect(marks(mainXml(file))).toEqual([
      'del Tegwin Sarre 2025-02-14T08:30:00Z "30"',
      'ins Tegwin Sarre 2025-02-14T08:30:00Z "35"',
    ]);
    expect(comments(file)).toEqual([]);
  });
});

describe("a set-aside whose set-aside part another tool dropped", () => {
  it("turned back is Tegwin's change, dated as the comment", async () => {
    const file = await asideThenDropped(PART);
    expect(mainXml(file, "/customXml/item1.xml")).toBe("");
    const [said] = comments(file);
    const date = /^Agent (\d{4}-\d\d-\d\d)T/u.exec(said ?? "")?.[1] ?? "none";
    turn(file, (l) => l.includes("↳ comment #1 by Agent"), "comment", "pending");
    const back = await runAo(["save", file], {});
    expect(back.exit, back.text).toBe(0);
    expect(back.text).toContain(`"30" reads "35", pending under Tegwin Sarre, ${date}.`);
    expect(marks(mainXml(file)).map((m) => m.replace(/T[\d:]+Z/u, ""))).toEqual([
      `del Tegwin Sarre ${date} "30"`,
      `ins Tegwin Sarre ${date} "35"`,
    ]);
    expect(comments(file)).toEqual([]);
  });
});
