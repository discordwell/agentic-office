// A table row deleted together with its cells' colours on the table line asks for nothing: the colours went with the
// cells, so the save writes the deletion alone and names no cell as staying.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const FILLS: Readonly<Record<string, string>> = { clear: "93C47D", silted: "E06666" };

/** A deck whose slide 2 holds a table of ditches, each state cell filled by its word, saved twice. */
async function ditches(): Promise<string> {
  const file = written("Ditches.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  const rows = ["| north ditch | clear |", "| mill cut | silted |", "| back drain | clear |"];
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [`# slide · layout "${layout}"`, "title: ditch checks", "content:", "  | ditch | state |"]
      .concat(rows.map((r) => `  ${r}`), "")
      .join("\n"),
  );
  expect((await ao("save", file)).exit).toBe(0);
  const path = slidePath(file, 2);
  const text = readFileSync(path, "utf8");
  const marks = [...text.matchAll(/\{([a-z0-9]+)\} (clear|silted) \|$/gmu)];
  const fills = marks.map((m) => `{${m[1] ?? ""}} ${FILLS[m[2] ?? ""] ?? ""}`).join(", ");
  writeFileSync(path, text.replace(/^(\{[a-z0-9]+\} content · table [^\n]*)$/mu, `$1 · cell fills ${fills}`));
  expect((await ao("save", file)).exit).toBe(0);
  return file;
}

it("deletes a row whose cell colour the same edit takes off the table line, naming no cell as staying", async () => {
  const file = await ditches();
  const path = slidePath(file, 2);
  const text = readFileSync(path, "utf8");
  const gone = /\{([a-z0-9]+)\} silted \|$/mu.exec(text)?.[1] ?? "";
  expect(text).toContain(`{${gone}} E06666`);
  const edited = text
    .split("\n")
    .filter((l) => !l.includes(" mill cut |"))
    .map((l) => l.replace(`, {${gone}} E06666`, ""))
    .join("\n");
  writeFileSync(path, edited);
  const s = await ao("save", file);
  const refused = s.text.split("\n").filter((l) => l.includes("not written"));
  expect({ exit: s.exit, refused, deleted: s.text.includes("row deleted") }).toEqual({
    exit: 0,
    refused: [],
    deleted: true,
  });
  const after = readFileSync(path, "utf8");
  expect({ row: after.includes("mill cut"), fills: (after.match(/93C47D/gu) ?? []).length }).toEqual({
    row: false,
    fills: 2,
  });
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
});

it("deletes a row whose `row N` colour the same edit takes off the table line, naming no row as staying", async () => {
  const file = await ditches();
  const path = slidePath(file, 2);
  const text = readFileSync(path, "utf8");
  const cell = /\{([a-z0-9]+)\} silted \|$/mu.exec(text)?.[1] ?? "";
  writeFileSync(path, text.replace(`{${cell}} E06666`, "row 3 FFE599"));
  expect((await ao("save", file)).exit).toBe(0);
  const whole = readFileSync(path, "utf8");
  expect(whole).toMatch(/cell fills .*row 3 FFE599/u);
  const edited = whole
    .split("\n")
    .filter((l) => !l.includes(" mill cut |"))
    .map((l) => l.replace(/, row 3 FFE599|row 3 FFE599, /u, ""))
    .join("\n");
  writeFileSync(path, edited);
  const s = await ao("save", file);
  const refused = s.text.split("\n").filter((l) => l.includes("not written"));
  expect({ exit: s.exit, refused, deleted: s.text.includes("row deleted") }).toEqual({
    exit: 0,
    refused: [],
    deleted: true,
  });
  expect(readFileSync(path, "utf8")).not.toContain("FFE599");
});
