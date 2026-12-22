// A colour a table's line gives the words of one cell is on the line the save writes back, whichever cell of its row it
// is, so the next edit finds it there and can change it.
import { readFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck, slideXml } from "./testing/new-deck.ts";

afterEach(removeCopies);

const TABLE = /^\{[a-z0-9]+\} table /u;
const text = (file: string): string => readFileSync(slidePath(file, 2), "utf8");
const line = (file: string): string => text(file).split("\n").find((l) => TABLE.test(l)) ?? "";
const cell = (file: string, words: string): string => new RegExp(`\\{([a-z0-9]+)\\} ${words} \\|`, "u").exec(text(file))?.[1] ?? "none";

it.each(["Name", "Oars", "Hazel", "4", "Medlar"])("the colour of the cell %s is shown on the table's line, and can be changed there", async (words) => {
  const { file } = await newDeck(
    '# slide · layout "Title Only"\ntitle: Who came\ntable · x 1.00 y 2.00 w 6.00 h 2.00:\n  | Name | Oars |\n  | Hazel | 4 |\n  | Medlar | 6 |',
  );
  const entry = `cell text {${cell(file, words)}} C0504D`;
  edit(file, 2, TABLE, (l) => `${l} · ${entry}`);
  expect((await ao("save", file)).exit).toBe(0);
  expect(line(file)).toContain(entry);
  edit(file, 2, TABLE, (l) => l.replace("C0504D", "7F7F7F"));
  const next = await ao("save", file);
  expect(next.exit, next.text).toBe(0);
  expect(line(file)).toContain(entry.replace("C0504D", "7F7F7F"));
  expect(slideXml(file, 2)).not.toContain("C0504D");
});
