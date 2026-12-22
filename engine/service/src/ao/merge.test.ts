// Edits to the body's files are laid onto a fresh layout as edits to one text, since the layout can cut it elsewhere.
import { describe, expect, it } from "vitest";
import { mergeFiles } from "./merge.ts";

const files = (...of: readonly (readonly [string, string])[]): Map<string, string> => new Map(of);
const BASE = files(["body/01-a.md", "{aaaaa1} One.\n{aaaaa2} Two.\n"], ["body/02-b.md", "{aaaaa3} Three.\n{aaaaa4} Four.\n"]);

describe("edits merged onto a layout that cuts the text elsewhere", () => {
  it("land in the file that holds their line now, under its new anchor", () => {
    const mine = new Map(BASE).set("body/02-b.md", "{aaaaa3} Three, mine.\n{aaaaa4} Four.\n");
    const fresh = files(["body/01-a.md", "{bbbbb1} One.\n{bbbbb2} Two.\n{bbbbb3} Three.\n"], ["body/02-b.md", "{bbbbb4} Four.\n"]);
    const m = mergeFiles(BASE, mine, fresh);
    expect([...m.texts]).toEqual([["body/01-a.md", "{bbbbb1} One.\n{bbbbb2} Two.\n{bbbbb3} Three, mine.\n"]]);
    expect(m.lost).toEqual([]);
  });

  it("stay the first file's where they are above its first line", () => {
    const mine = new Map(BASE).set("body/01-a.md", "Nought.\n{aaaaa1} One.\n{aaaaa2} Two.\n");
    const fresh = files(["body.md", "{bbbbb1} One.\n{bbbbb2} Two.\n{bbbbb3} Three.\n{bbbbb4} Four.\n"]);
    expect([...mergeFiles(BASE, mine, fresh).texts]).toEqual([
      ["body.md", "Nought.\n{bbbbb1} One.\n{bbbbb2} Two.\n{bbbbb3} Three.\n{bbbbb4} Four.\n"],
    ]);
  });

  it("are named by the file and line now there where the file changed their line", () => {
    const mine = new Map(BASE).set("body/02-b.md", "{aaaaa3} Three.\n{aaaaa4} Four, mine.\n");
    const fresh = files(["body/01-a.md", "{bbbbb1} One.\n"], ["body/02-b.md", "{bbbbb2} Two.\n{bbbbb3} Three.\n{bbbbb4} Four, theirs.\n"]);
    const m = mergeFiles(BASE, mine, fresh);
    expect(m.texts.size).toBe(0);
    expect(m.lost).toEqual([{ file: "body/02-b.md", line: 3, yours: "Four, mine.", now: "Four, theirs." }]);
  });
});
