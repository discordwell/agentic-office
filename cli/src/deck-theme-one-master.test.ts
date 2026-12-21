// theme.md's colours line on a deck of several masters changes the theme of the master its theme line names, and no
// other master's, though every theme holds the colour: LibreOffice saves a master for each layout, all of one theme.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { savedDeck } from "./testing/foot.ts";
import { copied, removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const DECK = join(import.meta.dirname, "testing/libreoffice-masters.pptx");

/** Each master's accent1, by the master's label. */
const accents = (file: string): Record<string, string> =>
  Object.fromEntries(savedDeck(file).deck.masters.map((m) => [m.label, m.theme.colors.accent1] as const));

it("changes the colour of the master the theme line names alone", async () => {
  const file = copied(DECK, "Slipway.pptx");
  await ao("open", file);
  const before = accents(file);
  const path = join(`${file}.ao`, "theme.md");
  const lines = readFileSync(path, "utf8").split("\n");
  const named = [...lines.entries()].filter(([, l]) => /^theme /u.test(l))[1];
  const master = /\(master "([^"]+)"/u.exec(named?.[1] ?? "")?.[1] ?? "";
  const colours = lines.findIndex((l, i) => i > (named?.[0] ?? 0) && l.startsWith("colours: "));
  lines[colours] = (lines[colours] ?? "").replace(/accent1 [0-9A-F]{6}/u, "accent1 7A1F5C");
  writeFileSync(path, lines.join("\n"));
  const saved = await ao("save", file);
  expect({ several: Object.keys(before).length > 1, exit: saved.exit, after: accents(file) }).toEqual({
    several: true,
    exit: 0,
    after: { ...before, [master]: "7A1F5C" },
  });
});
