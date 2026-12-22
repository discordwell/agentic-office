// The guide of a Word file with no field in it says how one is typed, and each token it shows, typed as it stands,
// saves as a field of its kind: a text field, a list, a date and a check box.
import { readFileSync, rmSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

it("the guide of a new Word file shows how a form field is typed, and what it shows saves as those fields", async () => {
  const file = written("Pond permit.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  const guide = readFileSync(join(`${file}.ao`, "README.md"), "utf8");
  const tokens = /make form fields: (.*)\.$/mu.exec(guide)?.[1]?.match(/⟦[^⟧]*⟧/gu) ?? [];
  expect(tokens).toHaveLength(4);
  editBody(file, (lines) => [
    ...tokens.map((t) => `Entry: ${t}`),
    ...lines.filter((l) => l.includes("⟦end of the document⟧")),
  ]);
  const out = await runAo(["save", file], {});
  expect(out.text).not.toMatch(/Not saved|Not written/u);
  expect(out.exit).toBe(0);
  const kinds = [...mainXml(file).matchAll(/<w:text\/>|<w:dropDownList>|<w:date>|<w14:checkbox\b/gu)];
  expect(kinds.map((m) => m[0])).toEqual([
    "<w:text/>",
    "<w:dropDownList>",
    "<w:date>",
    "<w14:checkbox",
  ]);
});
