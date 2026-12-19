// The deck guide says which line of a timeline step holds its date, and the drawing puts that line first whatever the
// order the step's lines are written in, so a step written by the guide draws its date first.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

it("names the line a timeline step's date goes on, which the step draws first", async () => {
  const file = written("Netting.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const guide = readFileSync(join(`${file}.ao`, "README.md"), "utf8");
  const line = /a timeline step's date goes on `([a-z]+):`/u.exec(guide)?.[1];
  expect(line).toBe("heading");
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [
      `# slide · layout "${layout}"`,
      "title: Mending plan",
      "pieces · timeline",
      "  - label: Caulking",
      `    ${line ?? "heading"}: 2031-05-03`,
      "    text: Hulls first",
      "  - label: Tarring",
      `    ${line ?? "heading"}: 2031-06-09`,
      "",
    ].join("\n"),
  );
  expect((await ao("save", file)).exit).toBe(0);
  // Each line without its bold marks; the first paragraph of the box that holds a date.
  const lines = readFileSync(slidePath(file, 2), "utf8").replace(/\*/gu, "").split("\n");
  const firstUnder = (date: string): string | undefined => {
    const k = lines.findIndex((l) => l.trim().endsWith(` ${date}`));
    const head = k < 0 ? -2 : lines.slice(0, k).findLastIndex((l) => / text box · /u.test(l));
    return lines[head + 1]?.trim().replace(/^\{[a-z0-9]+\} /u, "");
  };
  expect([firstUnder("2031-05-03"), firstUnder("2031-06-09")]).toEqual(["2031-05-03", "2031-06-09"]);
});
