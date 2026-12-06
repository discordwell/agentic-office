// The plugin's one skill: a body short enough to load whole when a document comes up, and a description that names
// each of the four formats, so the skill is picked for any of them.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { expect, it } from "vitest";

const SKILL = readFileSync(join(import.meta.dirname, "../../plugin/skills/office/SKILL.md"), "utf8");
const [, head = "", body = ""] = SKILL.split("---");
const description = /description: "(.*)"/u.exec(head)?.[1] ?? "";

it("keeps the skill's body within 1,500 characters and its description within Claude Code's 1,024", () => {
  expect(body.trim().length).toBeLessThanOrEqual(1_500);
  expect(description.length).toBeLessThanOrEqual(1_024);
});

it("names each of the four formats by its name and its extension", () => {
  for (const word of ["Word", "workbook", "deck", "PDF", "docx", "xlsx", "pptx", "pdf"])
    expect(description).toContain(word);
});
