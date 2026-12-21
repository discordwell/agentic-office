// A deck's notes pages drawn with every word of its speaker notes, seen through a stand-in soffice that answers as
// LibreOffice does: it draws a line that outgrows the notes page below the page's foot. The deck is then handed over
// again with those notes going on on a page of their own, or a little smaller; the receipt says which. What a drawing
// lacks of a slide, a cell or a paragraph is named. The real one is run by pdf-notes-whole.harness.ts.
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { readDeck } from "@agentic-office/service/core/pml";
import { runAo } from "./cli.ts";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { removeCopies } from "./testing/files.ts";
import { rakuDeck } from "./testing/notes-deck.ts";
import { besides, folderLines, pageMd, removeFolders, textPdf, type TextPage } from "./testing/page-files.ts";
import { soundingsBook, surveyReport } from "./testing/print-sources.ts";

afterEach(() => {
  removeFolders();
  removeCanned();
  removeCopies();
});

const rungs = (n: number): string[] => Array.from({ length: n }, (_, i) => `Rung ${i + 1} of the raku.`);

/** A notes page as LibreOffice writes it: the slide's words, then the notes a line each, 14 pt apart from mid-page. */
const notesPage = (slide: number, notes: readonly string[]): TextPage => ({
  size: [540, 720],
  lines: [`Raku ${slide}`, `Verse on pot ${slide}`],
  draw: notes.map((l, i) => `BT /F1 12 Tf 72 ${720 - 360 - i * 14} Td (${l}) Tj ET`).join("\n"),
});

interface SentNotes {
  /** Each slide's notes, a paragraph each. */
  readonly notes: readonly string[][];
  /** The sizes the notes of the first slide state, in points. */
  readonly sizes: readonly (number | undefined)[];
}
function notesOf(bytes: Uint8Array | undefined): SentNotes {
  const opened = openPackage(bytes ?? new Uint8Array(), DEFAULT_LIMITS, ["presentation"]);
  const deck = opened.ok ? readDeck(opened.doc) : null;
  if (deck === null || !deck.ok) throw new Error("the deck handed over does not read");
  const paras = deck.model.slides.map((s) => s.notes?.body?.paragraphs ?? []);
  const runs = (paras[0] ?? []).flatMap((p) => p.runs.flatMap((r) => (r.kind === "text" ? [r.props.size] : [])));
  return {
    notes: paras.map((ps) => ps.map((p) => p.runs.map((r) => (r.kind === "text" ? r.text : "")).join(""))),
    sizes: [...new Set(runs)].map((s) => (s === undefined ? undefined : s / 100)),
  };
}

async function drawn(deck: Uint8Array, answers: readonly Uint8Array[]) {
  const office = cannedSoffice(answers);
  const f = besides({ "raku.pptx": deck });
  const made = join(dirname(f["raku.pptx"] ?? ""), "talk.pdf");
  const said = await runAo(["new", made, "--from", `${f["raku.pptx"]} · slides with notes`], office.env);
  expect(said.exit).toBe(0);
  const order = folderLines(made, "page-order.md").filter((l) => l.startsWith("{"));
  return { made, order, receipt: said.text.split(".ao/ holds the PDF as text")[0] ?? "", sent: office.sent() };
}

it("goes on with notes too long for the page on a page of their own right after the slide's", async () => {
  const long = rungs(30);
  const short = ["Then take questions."];
  const r = await drawn(rakuDeck([long, short]), [
    textPdf([notesPage(1, long), notesPage(2, short)]),
    textPdf([
      notesPage(1, long.slice(0, 20)),
      notesPage(2, short),
      { size: [540, 720], lines: ["1  Raku 1", ...long.slice(20)] },
    ]),
  ]);
  const [first, second] = r.sent.map(notesOf);
  // The size the notes page sets: LibreOffice draws notes that state none at 20 pt.
  expect(first?.sizes).toEqual([12]);
  expect(second?.sizes).toEqual([12]);
  const [own = [], other, on = []] = second?.notes ?? [];
  expect(other).toEqual(short);
  expect(on[0]).toBe("1  Raku 1");
  expect([...own, ...on.slice(1)]).toEqual(long);
  // 720 pt less the foot's half inch hold the lines whose baseline is above 684 pt: at most 24.
  expect(own.length).toBeGreaterThan(15);
  expect(own.length).toBeLessThanOrEqual(24);
  expect(r.order.length).toBe(3);
  expect(pageMd(r.made, 2)).toContain("Rung 30 of the raku.");
  expect(pageMd(r.made, 3)).toContain("Then take questions.");
  expect(r.receipt).toMatch(/those of slide 1 run on to a page of its own/u);
  expect(r.receipt).not.toContain("Not in the PDF");
}, 60_000);

it("draws notes a line or two too long a little smaller, never under 9 pt, and says the size", async () => {
  const notes = rungs(26);
  const whole = textPdf([notesPage(1, notes.slice(0, 20))]);
  const r = await drawn(rakuDeck([notes]), [textPdf([notesPage(1, notes)]), whole]);
  expect(r.sent.length).toBe(2);
  const second = notesOf(r.sent[1]);
  expect(second.notes).toEqual([notes]);
  expect(second.sizes.length).toBe(1);
  expect(second.sizes[0]).toBeGreaterThanOrEqual(9);
  expect(second.sizes[0]).toBeLessThan(12);
  expect(r.receipt).toMatch(/smaller to fit under the slide: slide 1's at \d+(\.\d)? pt/u);
  // The stand-in's second drawing leaves six rungs out: they are named, not passed over.
  expect(r.receipt).toMatch(/Not in the PDF: some words of "raku\.pptx": slide 1's notes, the first "21"/u);
}, 60_000);

it("names the slide, the cell or the paragraph whose words the drawing lacks", async () => {
  const deck = rakuDeck([["Say it slowly."], ["Then stop."]]);
  const words = textPdf([{ lines: ["Raku 1", "Verse on pot 1"] }, { lines: ["Raku 2", "Verse on"] }]);
  const book = textPdf([
    { lines: ["Gauge Floats Gauge 1 Gauge 2 Gauge 3 All Part Count Found spindle"] },
  ]);
  const report = textPdf([{ lines: ["Float survey", "The floats were checked at dusk by two divers."] }]);
  const cases: [string, Uint8Array, Uint8Array, RegExp][] = [
    ["raku.pptx", deck, words, /slide 2, the first "pot"/u],
    ["book.xlsx", soundingsBook(), book, /A3 of "Gaskets", the first "cotter"/u],
    ["survey.docx", surveyReport(), report, /the paragraph "Three floats need new tethers\.", the first "Three"/u],
  ];
  for (const [name, bytes, pdf, named] of cases) {
    const f = besides({ [name]: bytes });
    const ask = name === "book.xlsx" ? ' · sheets "Tally", "Gaskets"' : "";
    const made = join(dirname(f[name] ?? ""), "made.pdf");
    const said = await runAo(["new", made, "--from", `${f[name]}${ask}`], cannedSoffice([pdf]).env);
    expect(said.exit).toBe(0);
    expect(said.text).toMatch(named);
    expect(said.text).toContain(`Not in the PDF: some words of "${name}"`);
  }
}, 60_000);
