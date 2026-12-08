// The skill's words on running ao hold for every install the README describes: the plugin puts ao on the PATH, but an
// install by hand may not (the README's "With Codex, by hand"), and the skill then runs ao by its own launcher. So the
// description, which a client shows before the body, and the body each name the launcher with the PATH.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { expect, it } from "vitest";

const SKILL = readFileSync(
  join(import.meta.dirname, "../../plugin/skills/office/SKILL.md"),
  "utf8",
);
const [, head = "", body = ""] = SKILL.split("---");
const description = /description: "(.*)"/u.exec(head)?.[1] ?? "";

it("names the skill's launcher wherever it speaks of ao on the PATH, as an install by hand may lack it", () => {
  for (const words of [description, body]) {
    expect(words).toContain("PATH");
    expect(words).toContain("scripts/ao");
  }
});
