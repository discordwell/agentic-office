// A piece of a Word file has one anchor: the same at every open of the same file, on every machine, and through a save,
// a close, an undo or another program's change where the piece itself did not change. An agent's second request finds
// the lines its first one named.
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import {
  anchoredLines,
  anchorOf,
  backOnThisMachine,
  changedOutside,
  onAnotherMachine,
} from "./testing/anchors.ts";
import { copied, editBody, inserted, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

beforeEach(onAnotherMachine);
afterEach(() => {
  removeCopies();
  backOnThisMachine();
});

let ids = 0x2b41c07a;
/** A paragraph as Word writes one, with an id of its own, or as other programs do, with none. */
const para = (own: boolean, text: string): string =>
  `<w:p${own ? ` w14:paraId="${(ids += 0x01f3a5).toString(16).toUpperCase()}"` : ""}>${text === "" ? "" : `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`}</w:p>`;
const row = (own: boolean, ...cells: string[]): string =>
  `<w:tr>${cells.map((c) => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${para(own, c)}</w:tc>`).join("")}</w:tr>`;

/** Lines that differ, lines alike, lines of no words, and rows alike. */
const blocks = (own: boolean): string =>
  [
    para(own, "The loft opens at seven every day."),
    para(own, ""),
    para(own, "Signed:"),
    para(own, "Each bay holds four racks of rope."),
    para(own, ""),
    para(own, "Signed:"),
    `<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${row(own, "Hemp", "12")}${row(own, "Sisal", "12")}${row(own, "", "")}${row(own, "", "")}</w:tbl>`,
    para(own, "The loft closes when the last boat is in."),
  ].join("");

const file = (own: boolean): string => wordFile("Loft.docx", blocks(own));
const lines = (at: string): string[] => anchoredLines(at).map((l) => `${l.anchor} ${l.rest}`);
const anchors = (at: string): string[] => anchoredLines(at).map((l) => l.anchor);
/** The lines whose words neither side changed, by their words, the ones alike in their order. */
const shared = (a: readonly string[], b: readonly string[]): string[] => a.filter((l) => b.includes(l));

const change = (at: string, from: string, to: string): void =>
  editBody(at, (all) => all.map((l) => l.replace(from, to)));

describe.each([
  ["whose paragraphs have ids of their own", true],
  ["without paragraph ids", false],
])("a Word file %s", (_, own) => {
  it("has the same anchors at every open and on every machine, no two alike", async () => {
    const at = file(own);
    await ao("open", at);
    const first = lines(at);
    await ao("close", at);
    await ao("open", at);
    const second = lines(at);
    onAnotherMachine();
    const copy = copied(at, "Loft.docx");
    await ao("open", copy);
    expect(first.length).toBeGreaterThan(10);
    expect({ second, elsewhere: lines(copy) }).toEqual({ second: first, elsewhere: first });
    expect(new Set(anchors(at)).size).toBe(first.length);
  });

  it("keeps every anchor through a save and a close, a changed line's and a new line's too", async () => {
    const at = file(own);
    await ao("open", at);
    const before = lines(at);
    change(at, "four racks", "five racks");
    editBody(at, inserted("The loft opens", "Boots stay at the door."));
    const saved = await ao("save", at);
    expect(saved.exit, saved.text).toBe(0);
    const after = lines(at);
    expect(shared(before, after)).toHaveLength(before.length - 1);
    await ao("close", at);
    await ao("open", at);
    expect(lines(at)).toEqual(after);
  });

  it("keeps the anchor of every line a save left alone on a machine that saw none of it", async () => {
    const at = file(own);
    await ao("open", at);
    const before = lines(at);
    change(at, "last boat", "last skiff");
    expect((await ao("save", at, "--close")).exit).toBe(0);
    onAnotherMachine();
    await ao("open", at);
    expect(shared(before, lines(at))).toHaveLength(before.length - 1);
  });

  it("has the anchors it had once an undo took the save back, before a close and after one", async () => {
    const at = file(own);
    await ao("open", at);
    const before = lines(at);
    change(at, "four racks", "five racks");
    await ao("save", at);
    await ao("undo", at);
    expect(lines(at)).toEqual(before);
    change(at, "four racks", "six racks");
    await ao("save", at, "--close");
    await ao("undo", at);
    await ao("open", at);
    expect(lines(at)).toEqual(before);
  });

  it.each([
    ["while the folder is open", false],
    ["after a close", true],
  ])("keeps the anchor of each line another program left alone, changed %s", async (_when, closed) => {
    const at = file(own);
    await ao("open", at);
    editBody(at, inserted("The loft opens", "Boots stay at the door."));
    change(at, "last boat", "last skiff");
    await ao("save", at);
    const before = lines(at);
    if (closed) await ao("close", at);
    changedOutside(at, (xml) =>
      xml
        .replace("four racks", "nine racks")
        .replace("<w:body>", `<w:body>${para(own, "Hours and stores")}`),
    );
    await ao("open", at);
    const now = lines(at);
    expect(now).toHaveLength(before.length + 1);
    expect(shared(before, now)).toHaveLength(before.length - 1);
    expect(before).not.toContainEqual(expect.stringContaining(anchorOf(at, "Hours and stores")));
  });
});

it("gives a long file's lines one anchor each", async () => {
  const at = wordFile(
    "Register.docx",
    Array.from({ length: 6000 }, (_, i) => para(false, i % 3 === 0 ? "" : `Entry ${i % 700}`)).join(""),
  );
  await ao("open", at);
  const all = anchors(at);
  expect(new Set(all).size).toBe(all.length);
  expect(all.length).toBeGreaterThanOrEqual(6000);
});
