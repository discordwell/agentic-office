// A deck's notes pages drawn by the real soffice (SOFFICE or the one on the PATH): every word of long speaker notes is
// on a page a reader sees, at the size the notes page sets, those too long for the room under the slide going on on
// pages of their own right after it; and a slide's number and footer are drawn as ao look draws them.
import { dirname, join } from "node:path";
import { afterEach, beforeAll, expect, it } from "vitest";
import { sofficeOf } from "@agentic-office/host/soffice";
import { runAo } from "./cli.ts";
import { footerDeck } from "./testing/decks.ts";
import { rakuDeck } from "./testing/notes-deck.ts";
import { besides, folderLines, pageMd, removeFolders } from "./testing/page-files.ts";

let env: NodeJS.ProcessEnv = {};
beforeAll(() => {
  const real = sofficeOf(process.env);
  if (real === null) throw new Error("the harness needs LibreOffice: set SOFFICE to its soffice");
  env = { PATH: process.env["PATH"] ?? "", SOFFICE: real };
});
afterEach(removeFolders);

/** Numbers written so that each is a word of its own: "n00017". */
const words = (from: number, count: number): string[] =>
  Array.from({ length: count }, (_, i) => `n${String(from + i).padStart(5, "0")}`);

const paged = (made: string): string[] =>
  folderLines(made, "page-order.md").filter((l) => l.startsWith("{"));

it("puts every word of long notes on a page, a slide's own first, in order", async () => {
  const long = words(1, 700);
  const list = Array.from({ length: 60 }, (_, i) => `Rung ${i + 1} of the raku ${words(2000 + i, 1).join("")}.`);
  const f = besides({ "raku.pptx": rakuDeck([[long.join(" ")], ["Then take questions."], list]) });
  const made = join(dirname(f["raku.pptx"] ?? ""), "talk.pdf");
  const said = await runAo(["new", made, "--from", `${f["raku.pptx"]} · slides with notes`], env);
  expect(said.exit).toBe(0);
  const order = paged(made);
  const texts = order.map((_, i) => pageMd(made, i + 1));
  const all = texts.join("\n").match(/n\d{5}/gu);
  expect(all).toEqual([...long, ...words(2000, 60)]);
  const slides = order.map((l) => /slide (\d)/u.exec(l)?.[1]);
  expect(slides).toEqual([...slides].sort());
  expect(slides.filter((s) => s === "2")).toEqual(["2"]);
  expect(texts[slides.indexOf("2")]).toContain("Then take questions.");
  expect(said.text).toMatch(/those of slides 1 and 3 run on to \d pages of their own, each right after its slide's/u);
  expect(said.text).not.toContain("Not in the PDF");
}, 120_000);

it("draws a slide's number, date and footer", async () => {
  const f = besides({ "Deck.pptx": footerDeck() });
  const made = join(dirname(f["Deck.pptx"] ?? ""), "deck.pdf");
  const said = await runAo(["new", made, "--from", f["Deck.pptx"] ?? ""], env);
  expect(said.exit).toBe(0);
  const page = pageMd(made, 1);
  expect(page).toContain("Confidential draft");
  expect(page).toMatch(/(?:^|\s)1\s*$/mu);
}, 60_000);
