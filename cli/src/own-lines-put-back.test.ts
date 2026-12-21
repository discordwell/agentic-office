// styles.md's lines that ao writes itself: the "Defined, on no line yet:" list, a table's line and the help line. An
// edit of one asks nothing of the file, so it is no refusal and holds neither a save nor a close: the save writes the
// rest, puts the line back as the file has it then, and says so once. A line typed there that is none of these is
// still refused with where its look goes.
import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { aoMade, SAVES } from "./testing/lists.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const stylesOf = (file: string): string[] =>
  readFileSync(`${file}.ao/styles.md`, "utf8").split("\n");
/** styles.md's line `k`, or the one that starts so, through `edit`; an edit of null takes it out. */
function editLine(file: string, start: string, edit: (l: string) => string | null): void {
  const lines = stylesOf(file).flatMap((l) => {
    const now = l.startsWith(start) ? edit(l) : l;
    return now === null ? [] : [now];
  });
  writeFileSync(`${file}.ao/styles.md`, lines.join("\n"));
}
const DEFINED = "Defined, on no line yet:";
const definedOf = (file: string): string => stylesOf(file).find((l) => l.startsWith(DEFINED)) ?? "";
const run = (...args: string[]) => runAo(args, {});

const room = (): Promise<string> =>
  aoMade("Reading room.docx", [
    "Pellam Weir Boat Shed",
    "Open on weekdays from nine.",
    "[Table Grid] ⟦table⟧",
    "| Desk | Lamp |",
    "| Two | Green |",
  ]);
/** The first line given the Title style, as an agent does it. */
const retitled = (file: string): void =>
  editBody(file, (ls) => ls.map((l) => l.replace("} Pellam Weir", "} [Title] Pellam Weir")));

describe("an edit of styles.md's list of styles on no line", () => {
  it.each(SAVES)(
    "a $how save writes the rest, puts the list back as it is then, and closes",
    async ({ flags }) => {
      const file = await room();
      retitled(file);
      // The style the save puts in use and two more taken off, so the line is as neither the old nor the new list.
      editLine(file, DEFINED, (l) => l.replace(/ \[Title\] ·| \[Subtitle\] ·| · \[Quote\]/gu, ""));
      const at = stylesOf(file).findIndex((l) => l.startsWith(DEFINED)) + 1;
      const saved = await run("save", file, ...flags);
      expect(saved.exit, saved.text).toBe(0);
      expect(mainXml(file)).toContain('<w:pStyle w:val="Title"/>');
      expect(saved.text).not.toContain("Not written");
      expect(saved.text.match(/ao's own line/gu)).toHaveLength(1);
      expect(saved.text).toContain(`- note: styles.md line ${at}: ao's own line`);
      expect(definedOf(file)).not.toContain("[Title]");
      expect(definedOf(file)).toContain("[Subtitle]");
      expect(definedOf(file)).toContain("[Quote]");
      const closed = await run("close", file);
      expect(closed.exit, closed.text).toBe(0);
    },
  );

  it("alone asks for no save: the save says nothing was written, and a close needs none", async () => {
    const file = await room();
    const had = definedOf(file);
    editLine(file, DEFINED, () => `${DEFINED} none`);
    const saved = await run("save", file);
    expect(saved.exit, saved.text).toBe(0);
    expect(saved.text).toContain("nothing was written");
    expect(saved.text).not.toContain("already as the file has them");
    expect(definedOf(file)).toBe(had);
    editLine(file, DEFINED, () => `${DEFINED} none`);
    const closed = await run("close", file);
    expect(closed.exit, closed.text).toBe(0);
    expect(existsSync(`${file}.ao`)).toBe(false);
  });

  it("beside a line no save takes leaves that line alone as not written", async () => {
    const file = await room();
    editLine(file, DEFINED, (l) => `Letters in Georgia, please\n${l.replace(" · [Quote]", "")}`);
    editBody(file, (ls) => ls.map((l) => l.replace("from nine", "from ten")));
    const saved = await run("save", file);
    expect(saved.exit).toBe(1);
    const at = stylesOf(file).indexOf("Letters in Georgia, please") + 1;
    expect(at).toBeGreaterThan(0);
    expect(saved.text).toContain(`styles.md line ${at}: Only a style's line here takes a change`);
    expect(definedOf(file)).toContain("[Quote]");
    expect((await run("close", file)).exit).toBe(1);
  });
});

describe("an edit of another line ao writes in styles.md", () => {
  it("a table's line: the save writes the rest and says where a table's look goes", async () => {
    const file = await room();
    const had = stylesOf(file).find((l) => l.startsWith("table ")) ?? "";
    expect(had).toContain("Table Grid");
    retitled(file);
    editLine(file, "table ", (l) => l.replace("Table Grid", "Table Grid · shaded header"));
    const saved = await run("save", file);
    expect(saved.exit, saved.text).toBe(0);
    expect(saved.text).toContain("go on its ⟦table⟧ line in the body");
    expect(stylesOf(file)).toContain(had);
    expect((await run("close", file)).exit).toBe(0);
  });

  it("the help line: the save writes the rest and puts it back", async () => {
    const file = await room();
    const had = stylesOf(file)[1] ?? "";
    retitled(file);
    editLine(file, "To change a style's look", (l) => l.slice(0, 60));
    const saved = await run("save", file);
    expect(saved.exit, saved.text).toBe(0);
    expect(stylesOf(file)[1]).toBe(had);
  });

  it("a table's line the file has none of, typed, is refused with where its look goes", async () => {
    const file = await aoMade("Reading desk.docx", ["Open on weekdays from nine."]);
    editLine(file, DEFINED, (l) => `table       Table Grid · shaded header\n${l}`);
    const saved = await run("save", file);
    expect(saved.exit).toBe(1);
    expect(saved.text).toContain("Only a style's line here takes a change");
  });
});
