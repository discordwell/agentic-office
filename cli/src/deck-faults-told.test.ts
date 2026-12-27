// A save ends with the faults it made that still stand, each once however many slides have it, and never one the deck
// was opened with.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, type GPiece, type GSlide } from "@agentic-office/bench/generator/pptx";
import type { DeckModel } from "@agentic-office/service/core/pml";
import type { PartName } from "@agentic-office/types";
import { afterEach, describe, expect, it, vi } from "vitest";
import { ao, edit, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import { wordsBoxOn } from "./testing/deck-ink.ts";
import { generatedDeck, partsRewritten } from "./testing/decks.ts";
import { copied, removeCopies, written } from "./testing/files.ts";
import { boxOf, contentOf, smallDeck, titleOf } from "./testing/small-deck.ts";

describe("on a slide this save did not change", () => {
  afterEach(removeCopies);

  /** Words that take about six lines in a text box 6.00 in wide, so they overflow its three. */
  const LONG = Array.from({ length: 6 }, () => "Many more words than the box has room for").join(" ");

  /** Slide 3 with a box that overflows when the file is opened; slides 2 and 5 with a box whose words fit. */
  const deck = (): Uint8Array => {
    let bytes = wordsBoxOn(generatedDeck("briefing.6"), 3, { x: 1, y: 1 }, 0, LONG);
    bytes = wordsBoxOn(bytes, 5, { x: 1, y: 1 }, 0, "Fits on slide five");
    return wordsBoxOn(bytes, 2, { x: 1, y: 1 }, 0, "Fits on slide two");
  };

  /** A save's answer split where the faults new since open start: its last section. */
  function split(text: string): { readonly before: string[]; readonly open: string[] } {
    const lines = text.split("\n");
    const at = lines.findIndex((l) => /new since ao open/iu.test(l));
    return at < 0
      ? { before: lines, open: [] }
      : { before: lines.slice(0, at), open: lines.slice(at) };
  }

  const stillOpen = (text: string): string[] => split(text).open;

  const overflowOn = (n: number) =>
    new RegExp(
      `^- slides/0${n}-[a-z0-9]+\\.md line \\d+ \\{[a-z0-9]+\\} [^:]*: ⚑ overflows by `,
      "u",
    );

  describe("the faults a save leaves open", () => {
    it("names a fault an earlier save made on a slide this save did not change, and none the file had at open", async () => {
      const file = written("Deck.pptx", deck());
      await ao("open", file);
      edit(file, 5, /: Fits on slide five$/u, (l) => l.replace("Fits on slide five", LONG));
      const first = await ao("save", file);
      edit(file, 2, /: Fits on slide two$/u, (l) => l.replace("Fits on slide two", "Still fits"));
      const second = await ao("save", file);
      const [made, kept] = [stillOpen(first.text), stillOpen(second.text)];
      expect({
        first: made.some((l) => overflowOn(5).test(l)),
        second: kept.some((l) => overflowOn(5).test(l)),
        // The rest of the second save's answer is of slide 2 alone.
        elsewhere: split(second.text).before.filter((l) => l.includes("slides/05-")),
        opened: [...made, ...kept].filter((l) => l.startsWith("- slides/03-")),
      }).toEqual({ first: true, second: true, elsewhere: [], opened: [] });
    });

    it("names after another program's change and a second open what a save and that program made, and none the deck had", async () => {
      const file = written("Deck.pptx", deck());
      await ao("open", file);
      edit(file, 5, /: Fits on slide five$/u, (l) => l.replace("Fits on slide five", LONG));
      await ao("save", file);
      const second = (d: DeckModel): PartName[] => d.slides.slice(1, 2).map((s) => s.part);
      const outside = (xml: string): string => xml.replace("Fits on slide two", LONG);
      writeFileSync(file, partsRewritten(new Uint8Array(readFileSync(file)), second, outside));
      expect((await ao("open", file)).text).toContain("changed on disk since");
      pieceAdded(file, 4, "text box · x 1.00 y 1.00 w 2.00 h 0.50: Tally");
      const open = stillOpen((await ao("save", file)).text);
      expect({
        byTheSave: open.some((l) => overflowOn(5).test(l)),
        byTheProgram: open.some((l) => overflowOn(2).test(l)),
        had: open.filter((l) => l.startsWith("- slides/03-")),
      }).toEqual({ byTheSave: true, byTheProgram: true, had: [] });
    });
  });
});

describe("over a close and another open", () => {
  afterEach(() => {
    vi.unstubAllEnvs();
    removeCopies();
  });

  const LONG = "The ferry carried fewer lorries than the winter before, and the quay stood empty on most Mondays";

  const quay = (upper: string): Uint8Array =>
    smallDeck("Quay", [
      { layout: "Title Only", pieces: [titleOf("Lorries"), boxOf("Upper", 2, upper), boxOf("Lower", 5, "Counted at the gate")] },
    ]);

  const OVERFLOW = / rectangle: ⚑ overflows by | text box: ⚑ overflows by /u;

  const NONE = "No fault new since ao open is left in the file.";

  /** A deck whose upper box this work made too full, closed over the one hand-over of that. */
  async function leftFull(): Promise<string> {
    const file = written("Quay.pptx", quay("Lorries by month"));
    await ao("open", file);
    edit(file, 1, /Lorries by month$/u, (l) => l.replace("Lorries by month", `${LONG}, ${LONG}`));
    await ao("save", file);
    expect((await ao("close", file)).exit).toBe(1);
    expect((await ao("close", file)).exit).toBe(0);
    return file;
  }

  /** What a save of one more change elsewhere on the slide says, the deck opened again. */
  async function savedAgain(file: string, was = "at the gate", now = "at the north gate"): Promise<string> {
    await ao("open", file);
    edit(file, 1, new RegExp(`${was}$`, "u"), (l) => l.replace(was, now));
    const saved = await ao("save", file);
    expect(saved.exit).toBe(0);
    return saved.text;
  }

  describe("a deck opened again after its close", () => {
    it("has a fault this work left named by the next save, and closes at once, as it was handed over before", async () => {
      const file = await leftFull();
      const text = await savedAgain(file);
      expect(text).not.toContain(NONE);
      expect(text.split("\n").at(-1)).toMatch(OVERFLOW);
      expect((await ao("close", file)).exit).toBe(0);
    });

    it("starts anew in another session", async () => {
      vi.stubEnv("CLAUDE_CODE_SESSION_ID", "first");
      const file = await leftFull();
      vi.stubEnv("CLAUDE_CODE_SESSION_ID", "second");
      expect((await savedAgain(file)).split("\n").at(-1)).toBe(NONE);
    });
  });
});

describe("one that comes back", () => {
  afterEach(removeCopies);

  /** A receipt's lines under a list's head, up to the next line that is not an item. */
  function listed(text: string, head: string): string[] {
    const lines = text.split("\n");
    const k = lines.findIndex((l) => l.startsWith(head));
    if (k < 0) return [];
    const rest = lines.slice(k + 1);
    const end = rest.findIndex((l) => !l.startsWith("- "));
    return end < 0 ? rest : rest.slice(0, end);
  }

  it("does not call new a chart's axis ⚑ it had at open that came back with a point put back", async () => {
    const made = written("Velk quarry.pptx", new Uint8Array());
    rmSync(made);
    expect((await ao("new", made)).exit).toBe(0);
    const theme = readFileSync(join(`${made}.ao`, "theme.md"), "utf8");
    const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
    writeFileSync(
      join(`${made}.ao`, "slides/02.md"),
      [
        `# slide · layout "${layout}"`,
        "title: Gravel bids by yard",
        "content: chart column",
        "  title: Yearly gravel bid",
        "  categories: Quoll Works · Siskin Barrow · Oast Ferry",
        '  series "Bid": 4318400 · 4244100 · 4096750',
        "",
      ].join("\n"),
    );
    expect((await ao("save", made)).exit).toBe(0);
    const file = copied(made, "Velk quarry came.pptx");
    expect((await ao("open", file)).exit).toBe(0);
    const axis = /⚑ the chart's scale/u;
    expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(axis);
    const series = /^ {2}series "Bid": /u;
    edit(file, 2, series, (l) => l.replace(/: [^·]+ · [^·]+ · [^·]+?( · colour|$)/u, ": (empty) · (empty) · (empty)$1"));
    await ao("save", file);
    expect(readFileSync(slidePath(file, 2), "utf8")).not.toMatch(axis);
    edit(file, 2, series, (l) => l.replace(": (empty) · (empty) · (empty)", ": (empty) · 4244100 · (empty)"));
    const back = await ao("save", file);
    expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(axis);
    expect({
      called: listed(back.text, "New ⚑ on the slides this save changed").filter((l) => axis.test(l)),
      toAnswer: back.text.includes("each new ⚑ listed above is still to answer"),
    }).toEqual({ called: [], toAnswer: false });
  });

  it("does not call new a chart's bare numbers that it had at open with more categories", async () => {
    const months = (values: readonly number[], names: readonly string[]): GSlide => ({
      layout: "Title Only",
      pieces: [titleOf("Loads carried"), { kind: "chart", name: "Loads", box: box(1, 2, 8, 4), chart: 0, alt: `Loads of ${names.join(", ")} up to ${Math.max(...values)}` }],
    });
    const [values, names] = [[10_400, 11_200, 12_800], ["May", "June", "July"]];
    const file = written("Loads.pptx", smallDeck("Loads", [months(values, names)], [], [{ title: "Loads", categories: names, series: [{ name: "Loads", values }] }]));
    const opened = await ao("open", file);
    expect(opened.text).toContain("axis numbers have no separators");
    edit(file, 1, /^ {2}categories: /u, () => "  categories: May · June");
    edit(file, 1, /^ {2}series "Loads": /u, (l) => l.replace(" · 12800", ""));
    const { text } = await ao("save", file);
    expect(text).toContain("June");
    expect(listed(text, "New ⚑ on the slides this save changed").filter((l) => l.includes("bare numbers"))).toEqual([]);
  });
});

describe("the same on many slides", () => {
  afterEach(removeCopies);

  /** A face no machine here has. */
  const FACE = { font: "Quillmark" };

  const placed = (name: string, x: number, y: number, w: number, h: number, text: string): GPiece => ({
    ...boxOf(name, y, text, FACE),
    box: box(x, y, w, h),
  });

  /** A hall's slide: its hours in one line, and `under` inches down a line under them. */
  const hall = (n: number, under = 3): GSlide => ({
    layout: "Title Only",
    pieces: [titleOf(`Hall ${n}`), placed("Hours", 1, 1.95, 6, 0.45, `Hours in hall ${n}`), boxOf("Desk", under, "Bring a lamp", FACE)],
  });

  const LONG = "Öffnungszeiten der Halle mit allen Räumen im Hof und am Tor";

  async function saved(slides: readonly GSlide[], change: (file: string) => void): Promise<{ text: string; last: string[]; file: string }> {
    const file = written("Halls.pptx", smallDeck("Halls", slides));
    await ao("open", file);
    change(file);
    const { text } = await ao("save", file);
    const lines = text.split("\n");
    const at = lines.findIndex((l) => l.startsWith("Faults new since ao open"));
    return { text, last: at < 0 ? [] : lines.slice(at + 1), file };
  }

  const translated = (file: string, slides: readonly number[]): void => {
    for (const n of slides) edit(file, n, /: Hours in hall/u, (l) => l.replace("Hours in hall", LONG));
  };

  describe("a fault that many slides have alike", () => {
    it("is one line with the slides, after the faults that are sure", async () => {
      const { text, last } = await saved([1, 2, 3, 4, 5, 6, 7].map((n) => hall(n)), (file) => {
        translated(file, [1, 2, 4, 5, 6]);
        edit(file, 7, /^\{[a-z0-9]+\} title /u, (l) => l.replace(/ · x [\d.]+ y [\d.]+ w [\d.]+ h [\d.]+/u, " · x 0.92 y 1.40 w 11.50 h 1.45"));
      });
      expect(last.map((l) => l.replace(/-[a-z0-9]{6}\.md/u, ".md").replace(/\{[a-z0-9]+\}/gu, "{}"))).toEqual([
        expect.stringMatching(/^- slides\/07\.md line \d+ \{\} .*in front of /u),
        "- slides/01.md line 4 {} text box: ⚑ may overflow: measured with a font of other widths; 4 more like it, on slides 2 and 4 to 6",
      ]);
      expect(text.match(/may overflow/gu)).toHaveLength(1);
    });
  });

  describe("two pieces on one another", () => {
    it("are named once where the save put them so, though each of them shows it", async () => {
      const { last } = await saved([hall(1), hall(2)], (file) => {
        edit(file, 2, /: Bring a lamp$/u, (l) => l.replace("y 3.00", "y 1.95").replace("Bring a lamp", LONG));
      });
      const [one = "", ...more] = last.filter((l) => !l.includes("may overflow"));
      expect({ one: /\{[a-z0-9]+\}.*\{[a-z0-9]+\}/u.test(one), more }).toEqual({ one: true, more: [] });
    });

    it("are no fault where a line more would bring their words a hair's breadth together", async () => {
      const fact = / · with a line more, words over the words of \{[a-z0-9]+\}[^:]*? (\d\.\d\d) in clears it/u;
      const reach = async (under: number): Promise<number | null> => {
        const { file, last } = await saved([hall(1, under)], (f) => translated(f, [1]));
        const by = fact.exec(readFileSync(slidePath(file, 1), "utf8"))?.[1];
        expect(last.some((l) => l.includes("with a line more"))).toBe(by !== undefined);
        return by === undefined ? null : Number(by);
      };
      const near = (await reach(2.6)) ?? 0;
      expect(near).toBeGreaterThan(0.05);
      expect(await reach(2.6 + near - 0.02)).toBeNull();
    });
  });
});

describe("a place left empty", () => {
  afterEach(removeCopies);

  const LIST = "Faults new since ao open that the file still has";

  /** The lines of a receipt from its closing list of faults on. */
  const closing = (text: string): string[] => {
    const lines = text.split("\n");
    const k = lines.findIndex((l) => l.startsWith(LIST));
    return k < 0 ? [] : lines.slice(k + 1);
  };

  it("lists no empty placeholder of a slide copied from one that had it at open", async () => {
    const file = written("Hives.pptx", smallDeck("Hives", [{ layout: "Title and Content", pieces: [titleOf("Hive and year"), contentOf([""])] }]));
    await ao("open", file);
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), readFileSync(slidePath(file, 1), "utf8").replace("Hive and year", "North hive, 2027"));
    const { text } = await ao("save", file);
    expect({ copied: /copied, with .* → "North hive, 2027"/u.test(text), listed: closing(text) }).toEqual({ copied: true, listed: [] });
  });
});

describe("figures that change alone", () => {
  afterEach(removeCopies);

  /** The ⚑ lines a receipt names as new, without their files, lines and anchors. */
  function named(text: string): string[] {
    const lines = text.split("\n");
    const at = lines.findIndex((l) => l.startsWith("New ⚑ on the slides this save changed"));
    const rest = at < 0 ? [] : lines.slice(at + 1);
    const end = rest.findIndex((l) => !/^- .* ⚑ /u.test(l));
    return (end < 0 ? rest : rest.slice(0, end)).map((l) => l.replace(/^.*?⚑ /u, ""));
  }

  /** A new deck whose slide 2 holds these lines in its content, saved. */
  async function deck(...lines: string[]): Promise<string> {
    const file = written("Barge log.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
    const slide = [`# slide · layout "${layout}"`, "title: Barge log", "content:", ...lines.map((l) => `  • ${l}`), ""];
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), slide.join("\n"));
    await ao("save", file);
    return file;
  }

  /** Slide 2's file changed, and the ⚑ lines the save of it names as new. */
  async function after(file: string, to: (text: string) => string): Promise<string[]> {
    const path = slidePath(file, 2);
    const was = readFileSync(path, "utf8");
    const now = to(was);
    expect(now).not.toBe(was);
    writeFileSync(path, now);
    const saved = await ao("save", file);
    expect(saved.exit).toBe(0);
    return named(saved.text);
  }

  const emptyPart = (file: string): string | undefined =>
    /⚑ content ends .*$/mu.exec(readFileSync(slidePath(file, 2), "utf8"))?.[0];

  it("names an empty part of a slide once, not again as a line taken off or put back changes its figures", async () => {
    const file = await deck("Locks opened", "Nine boats through");
    const before = emptyPart(file);
    expect(await after(file, (t) => t.replace(/^ .*Nine boats through\n/mu, ""))).toEqual([]);
    const less = emptyPart(file);
    expect(await after(file, (t) => t.replace(/^( .*Locks opened\n)/mu, "$1  • Nine boats through\n"))).toEqual([]);
    expect([before === undefined, less === undefined, less === before, emptyPart(file) === before]).toEqual([false, false, false, true]);
  });

  it("gives a line of two typed lines no ⚑ for taking two, and names one that wraps past them", async () => {
    const file = await deck("Locks opened", "Nine boats through", "Sluice greased");
    expect(await after(file, (t) => t.replace("Nine boats through", "Nine boats through↵Two boats turned"))).toEqual([]);
    const long = "Two boats turned back at the upper gate when the wind rose and the tow rope of the first one parted";
    const wrapped = await after(file, (t) => t.replace("Two boats turned", long));
    expect(wrapped).toEqual([expect.stringContaining("takes 3 lines where every other line in its box takes one")]);
  });
});

describe("a box only moved", () => {
  afterEach(removeCopies);

  const EMU = 914_400;

  const para = (words: string): string =>
    `<a:p><a:pPr algn="l"><a:buNone/></a:pPr><a:r><a:rPr lang="en-GB" sz="1400"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>${words}</a:t></a:r></a:p>`;

  /** A text box x 9.00 y 3.20 w 3.60 h 0.90 in with no insets and no autofit, its two paragraphs taller than it. */
  const tallBox = `<p:sp><p:nvSpPr><p:cNvPr id="971" name="Tally"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${9 * EMU}" y="${Math.round(3.2 * EMU)}"/><a:ext cx="${Math.round(3.6 * EMU)}" cy="${Math.round(0.9 * EMU)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="t"><a:noAutofit/></a:bodyPr><a:lstStyle/>${para("Boxes on the larch ride held 318 bats over eight nights.")}${para("Pipistrelles doubled on the last count at the upper beck.")}</p:txBody></p:sp>`;

  it("calls no fault of a box worse after a save that only moves it", async () => {
    const file = written("Bat boxes.pptx", new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const first = slidePath(file, 1);
    writeFileSync(
      first,
      readFileSync(first, "utf8")
        .replace(/^(\{[a-z0-9]+\} title .*): *$/mu, "$1: Bat boxes of the larch rides")
        .replace(/^ *⚑ empty placeholder.*\n/gmu, ""),
    );
    await ao("save", file);
    expect((await ao("close", file)).exit).toBe(0);
    writeFileSync(
      file,
      partsRewritten(
        readFileSync(file),
        (d) => [d.slides[0]?.part].filter((x) => x !== undefined),
        (xml) => xml.replace("</p:spTree>", `${tallBox}</p:spTree>`),
      ),
    );
    expect((await ao("open", file)).exit).toBe(0);
    const box = /^\{([a-z0-9]+)\} text box · x 9\.00 y 3\.20 /mu;
    const anchor = box.exec(readFileSync(slidePath(file, 1), "utf8"))?.[1] ?? "none";
    edit(file, 1, box, (l) => l.replace(" y 3.20 ", " y 3.30 "));
    const moved = await ao("save", file);
    expect(moved.text).toMatch(/moved to x 9\.00 y 3\.30/u);
    const now = readFileSync(slidePath(file, 1), "utf8").split("\n").find((l) => l.startsWith(`{${anchor}} `));
    expect(now).toContain("words over the layout's shape");
    expect(moved.text).toContain("No fault new since ao open is left in the file.");
  });
});
