// The plugin's one skill: a body short enough to load whole when a document comes up, and a description that names
// each of the four formats, so the skill is picked for any of them, and offers a new file in each format ao new makes.
// Every format's session reads the body and ao mcp's instructions, so neither speaks of tracked changes.
import { readFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { AO_INSTRUCTIONS } from "./mcp.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const SKILL = readFileSync(
  join(import.meta.dirname, "../../plugin/skills/office/SKILL.md"),
  "utf8",
);
const [, head = "", body = ""] = SKILL.split("---");
const description = /description: "(.*)"/u.exec(head)?.[1] ?? "";

it("keeps the skill's body within 1,461 characters and its description within Claude Code's 1,024", () => {
  expect(body.trim().length).toBeLessThanOrEqual(1_461);
  expect(description.length).toBeLessThanOrEqual(1_024);
});

it("names tracked changes once, in the description that picks it for a redline: the rest is the Word guide's, which no other format's session reads", () => {
  const said = (text: string): number => text.match(/track|redline/giu)?.length ?? 0;
  expect({
    description: said(description),
    body: said(body),
    mcp: said(AO_INSTRUCTIONS),
  }).toEqual({ description: 1, body: 0, mcp: 0 });
});

it("keeps a file something is made from as it is, a comparison among what is made, in the skill and ao mcp's instructions", () => {
  const made = (text: string): string =>
    /file you make something from \(([^)]*)\)/u.exec(text)?.[1] ?? "";
  expect({
    skill: made(body).includes("a comparison"),
    mcp: made(AO_INSTRUCTIONS).includes("a comparison"),
  }).toEqual({ skill: true, mcp: true });
});

it("counts what the change and its use need to work and what it makes untrue as part of it, and has the faults of the rest named, in the skill and ao mcp's instructions", () => {
  const said = (text: string): Record<string, boolean> => ({
    needs: /do unasked what the change and its use need to work, old faults included/iu.test(text),
    untrue: /put right what it breaks or makes untrue on every page, sheet and log/u.test(text),
    rest: /The rest stays: name its faults/u.test(text),
  });
  const all = { needs: true, untrue: true, rest: true };
  expect({ skill: said(body), mcp: said(AO_INSTRUCTIONS) }).toEqual({ skill: all, mcp: all });
});

it("names each of the four formats by its name and its extension", () => {
  for (const word of ["Word", "workbook", "deck", "PDF", "docx", "xlsx", "pptx", "pdf"])
    expect(description).toContain(word);
});

it("offers to make a new file in each format ao new makes", async () => {
  const offer = /to make a new ([^:]*):/u.exec(description)?.[1] ?? "";
  const dir = dirname(written("empty.txt", new Uint8Array()));
  const kinds = [
    ["New.docx", "Word file"],
    ["New.xlsx", "workbook"],
    ["New.pptx", "deck"],
  ];
  const made = [];
  for (const [name = "", word = ""] of kinds)
    made.push({ word, exit: (await runAo(["new", join(dir, name)], { PATH: "" })).exit });
  expect(made.map((m) => ({ ...m, offered: offer.includes(m.word) }))).toEqual(
    kinds.map(([, word]) => ({ word, exit: 0, offered: true })),
  );
});
