// A save looks for words its changes left untrue once the file is written. An error of that look costs nobody the save:
// the file has what was changed, and the receipt says what was not looked at.
import { readdirSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, expect, it, vi } from "vitest";
import { bookFile } from "./testing/books.ts";
import { ao, edit } from "./testing/deck-folder.ts";
import { footerDeck } from "./testing/decks.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { textPdf } from "./testing/page-files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

vi.mock("@agentic-office/service/ao", async (real) => ({
  ...(await real<typeof import("@agentic-office/service/ao")>()),
  untrueIn: () => {
    throw new RangeError("a fault\nin two lines");
  },
}));
afterEach(removeCopies);

const UNREAD = "ao could not read whether this save left other words of the file untrue: look at those that tell of what you changed. The error, a fault of ao's own: RangeError: a fault in two lines";
const swap = (path: string, from: string | RegExp, to: string): void => writeFileSync(path, readFileSync(path, "utf8").replace(from, to));

it.each<{ readonly kind: string; readonly made: () => string; readonly change: (file: string) => void; readonly shows: string }>([
  { kind: "a Word file", made: () => wordFile("Oars.docx", para("Six oars hang in the loft.") + para("Two are cracked.")), change: (f) => editBody(f, (lines) => lines.map((l) => l.replace("Six", "Seven"))), shows: "Seven oars" },
  {
    kind: "a workbook",
    made: () => {
      const s = new XSheet("Oars");
      s.line(1, 1, [{ v: "Oars" }, { v: 6 }]);
      return bookFile("Oars.xlsx", [s]);
    },
    change: (f) => swap(join(`${f}.ao`, "sheets/Oars.md"), /\b6\b/u, "7"),
    shows: "7",
  },
  { kind: "a deck", made: () => written("Oars.pptx", footerDeck()), change: (f) => edit(f, 1, /Findings/u, (l) => l.replace("Findings", "Counts")), shows: "Counts" },
  { kind: "a PDF", made: () => written("Oars.pdf", textPdf([{ lines: ["Oars one"] }, { lines: ["Oars two"] }])), change: (f) => swap(join(`${f}.ao`, "page-order.md"), /^.*page 2 ·.*\n?/mu, ""), shows: "page 1" },
])("a save of $kind stands, and says what was not looked at", async ({ made, change, shows }) => {
  const file = made();
  await ao("open", file);
  const was = readFileSync(file);
  change(file);
  const save = await ao("save", file);
  expect(save.exit, save.text).toBe(0);
  expect(save.text.split("\n").filter((l) => l === UNREAD)).toHaveLength(1);
  expect(readFileSync(file).equals(was)).toBe(false);
  await ao("close", file);
  await ao("open", file);
  const folder = `${file}.ao`;
  const texts = readdirSync(folder, { recursive: true, encoding: "utf8" }).filter((f) => f.endsWith(".md")).map((f) => readFileSync(join(folder, f), "utf8"));
  expect(texts.join("\n")).toContain(shows);
});
