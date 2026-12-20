// A new document's one empty paragraph written over by lines of which a first save holds some back: once those are
// fixed, the next save writes them after the lines saved before, and the empty paragraph goes, since lines follow
// it; it is kept only where it stays the body's last.
import { rmSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

/** Each paragraph's words, in order. */
const paragraphs = (xml: string): string[] =>
  [...xml.matchAll(/<w:p(?:[ >][\s\S]*?<\/w:p>|\/>)/gu)].map(([p]) =>
    [...p.matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((t) => t[1]).join(""),
  );

const LINES = [
  "Ref: 42",
  "Dear neighbour",
  "Address to be added",
  "Thank you for the ladder.",
  "The hedge was trimmed.",
  "With thanks",
];

describe("lines a first save held back, written by the next", () => {
  it("leave no empty paragraph between the lines saved before and them", async () => {
    const file = written("Hedge note.docx", new Uint8Array());
    rmSync(file);
    expect((await runAo(["new", file], {})).exit).toBe(0);
    // A line of a bracket alone reads as a style with no words, so it stands for the empty paragraph it replaces.
    const typed = [
      ...LINES.slice(0, 2),
      "[to be added]",
      LINES[3],
      `[Bogus Look] ${LINES[4]}`,
      LINES[5],
    ];
    editBody(file, (ls) => [...typed, ...ls.filter((l) => l.includes("⟦end of the document⟧"))]);
    const first = await runAo(["save", file], {});
    expect(first.text).toContain("Bogus Look");
    editBody(file, (ls) =>
      ls.map((l) => l.replace("[Bogus Look] ", "").replace(/^\[to be added\]$/u, LINES[2] ?? "")),
    );
    const second = await runAo(["save", file], {});
    expect(second.exit, second.text).toBe(0);
    expect(second.text).not.toContain("stays, empty");
    expect(paragraphs(mainXml(file))).toEqual(LINES);
  });
});
