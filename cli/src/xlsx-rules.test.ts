// format.md's rules and looks: a conditional format's line moves, grows or removes it, a line with words no rule has
// is refused with what to write instead, and a look line removed or narrowed clears the cells it no longer names.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile, shortColumn } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const at = (file: string, path: string): string => join(`${file}.ao`, path);
const read = (file: string, path: string): string => readFileSync(at(file, path), "utf8");
function edit(file: string, path: string, change: (text: string) => string): void {
  const was = read(file, path);
  const now = change(was);
  expect(now).not.toBe(was);
  writeFileSync(at(file, path), now);
}

async function opened(): Promise<string> {
  const file = bookFile("Items.xlsx", [shortColumn(20, 10)]);
  await runAo(["open", file], NO_RENDERER);
  return file;
}

describe("a conditional format's line in format.md", () => {
  it("moves the rule to the range the line names", async () => {
    const file = await opened();
    edit(file, "format.md", (t) => t.replace(/^conditional C2:C11: /mu, "conditional C2:C21: "));
    expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
    expect(read(file, "format.md")).toMatch(/^conditional C2:C21: /mu);
    expect(read(file, "sheets/Items.md")).toMatch(/^# conditional format on C2:C21: /mu);
  });

  it("grows the rule with the formula range under it when one save grows both lines", async () => {
    const file = await opened();
    edit(file, "sheets/Items.md", (t) => t.replace(/^C2:C11: =A2\*B2/mu, "C2:C21: =A2*B2"));
    edit(file, "format.md", (t) => t.replace(/^conditional C2:C11: /mu, "conditional C2:C21: "));
    expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
    expect(read(file, "format.md")).toMatch(/^conditional C2:C21: /mu);
  });

  it("removes the rule when the line is removed", async () => {
    const file = await opened();
    edit(file, "format.md", (t) => t.replace(/^conditional C2:C11: .*\n/mu, ""));
    expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
    expect(read(file, "format.md")).not.toMatch(/^conditional /mu);
    expect(read(file, "sheets/Items.md")).not.toMatch(/^# conditional format/mu);
  });

  it("refuses a line whose words no rule of the sheet has, and says what to write instead", async () => {
    const file = await opened();
    edit(file, "format.md", (t) =>
      t.replace(/^## Items$/mu, "## Items\nconditional A2:A5: red fill when A2>1"),
    );
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(1);
    expect(saved.text).toMatch(
      /a save makes no new (?:conditional )?rule: to give these cells a rule the sheet has/u,
    );
  });
});

describe("a look line in format.md", () => {
  it("removed, clears its range's look", async () => {
    const file = await opened();
    edit(file, "format.md", (t) => t.replace(/^A1:C1: .*\n/mu, ""));
    expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
    expect(read(file, "format.md")).not.toMatch(/^A1:/mu);
  });

  it("narrowed, clears the cells it no longer names and keeps the rest", async () => {
    const file = await opened();
    edit(file, "format.md", (t) => t.replace(/^A1:C1: /mu, "A1:B1: "));
    expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
    const looks = read(file, "format.md");
    expect(looks).toMatch(/^A1:B1: bold · fill E2EFDA$/mu);
    expect(looks).not.toMatch(/^(C1|A1:C1):/mu);
  });
});
