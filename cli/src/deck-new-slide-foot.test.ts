// A new slide shows its date, footer and number as the slides beside it do, and a line of its own for one is written
// or answered.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { unsealedText } from "@agentic-office/host/sealed";
import {
  DEFAULT_LIMITS,
  openPackage,
  packageParts,
  partXml,
  replaceParts,
  savePackage,
} from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { footOf, savedDeck } from "./testing/foot.ts";

afterEach(removeCopies);

const notWritten = (text: string): string[] => text.split("\n").filter((l) => l.includes(": not written: "));

describe("a footer of other words", () => {
  const FOOTER = "Heronry tally · dusk";

  const BOX = "text box · x 0.92 y 2.10 w 11.50 h 2.00 · text 24 pt";

  /** A starter deck whose deck.md sets the footer, with a slide that shows it. */
  async function deck(name: string): Promise<string> {
    const file = written(name, new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const md = join(`${file}.ao`, "deck.md");
    writeFileSync(md, readFileSync(md, "utf8").replace(/^footer: .*$/mu, `footer: ${FOOTER}`));
    writeFileSync(
      join(`${file}.ao`, "slides", "02-egrets.md"),
      `# slide · layout "Title Only"\ntitle: Roosting egrets\n${BOX}: Egret colony grew again.\n`,
    );
    expect((await ao("save", file)).exit).toBe(0);
    return file;
  }

  /** The not-written lines of a receipt, each without its file and line number. */
  const whys = (text: string): string[] => notWritten(text).map((l) => l.replace(/^- \S+ line \d+: not written: /u, ""));

  it("refuses a new slide's footer line of other words the same way at the next save, and ao close names it", async () => {
    const file = await deck("Heronry two.pptx");
    writeFileSync(
      join(`${file}.ao`, "slides", "03-chicks.md"),
      [
        '# slide · layout "Title Only"',
        "title: Fledged chicks",
        `${BOX}: Most nests fledged two.`,
        "footer · x 0.60 y 6.88 w 8.00 h 0.35: Heronry tally · dawn",
        "",
      ].join("\n"),
    );
    const why = `the footer's words are deck.md's \`footer:\` line, now "${FOOTER}": change them there, and delete this line`;
    const saved = await ao("save", file);
    expect(saved.text).toMatch(/: slide added from layout "Title Only": "Fledged chicks"$/mu);
    expect(notWritten(saved.text)).toEqual([`- slides/03-chicks.md line 4: not written: ${why}`]);
    const closed = await ao("close", file);
    expect(closed.text).toMatch(/^Not closed: .* holds edits no save took: slides\/03-[a-z0-9]+\.md\. /u);
    expect(whys((await ao("save", file)).text)).toEqual([why]);
  });
});

describe("the date", () => {
  const FIXTURE = readFileSync(join(import.meta.dirname, "testing/python-pptx-notes.pptx"));

  const LAYOUT = "Title and Content";

  const TYPED = '<a:r><a:rPr lang="en-US" dirty="0"/><a:t>7 June 2031</a:t></a:r>';

  const FIELD =
    '<a:fld id="{5BCAD085-E8A6-8845-BD4E-CB4CCA059FC4}" type="datetime1"><a:rPr lang="en-US"/><a:t>6/7/2031</a:t></a:fld>';

  /** The deck opened, each "Title and Content" slide showing `run` in its layout's date placeholder. */
  async function dated(name: string, run: string): Promise<string> {
    const bytes = partsRewritten(
      FIXTURE,
      (d) => {
        const own = d.masters.flatMap((m) => m.layouts).find((l) => l.name === LAYOUT);
        expect(own?.placeholders.find((p) => p.type === "dt")?.idx).toBe(10);
        return d.slides.filter((s) => s.layout === own?.part).map((s) => s.part);
      },
      (xml) =>
        xml.replace(
          "</p:spTree>",
          `<p:sp><p:nvSpPr><p:cNvPr id="90" name="Date Placeholder 89"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="dt" sz="half" idx="10"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p>${run}</a:p></p:txBody></p:sp></p:spTree>`,
        ),
    );
    const file = written(name, bytes);
    expect((await ao("open", file)).exit).toBe(0);
    return file;
  }

  /** The date line slide `n`'s file holds. */
  const dateLine = (file: string, n: number): string =>
    readFileSync(slidePath(file, n), "utf8").split("\n").find((l) => /^\{[a-z0-9]+\} date · /u.test(l)) ?? "";

  const dateOn = (file: string, n: number): string => dateLine(file, n).replace(/^.*: /u, "");

  /** The deck saved with a new slide after slide 2 whose date line is `line`. */
  async function added(file: string, line: string): Promise<{ exit: number; text: string }> {
    writeFileSync(
      join(`${file}.ao`, "slides", "02a.md"),
      `# slide · layout "${LAYOUT}"\ntitle: Moorings\ncontent:\n  Six are free\n${line}\n`,
    );
    return ao("save", file);
  }

  it("takes the date line another slide shows as the new slide's own", async () => {
    const file = await dated("Moorings.pptx", TYPED);
    const line = dateLine(file, 2).replace(/^\{[a-z0-9]+\}/u, "{c7d8e9}");
    const saved = await added(file, line);
    expect({ exit: saved.exit, not: notWritten(saved.text), date: dateOn(file, 3) }).toEqual({
      exit: 0,
      not: [],
      date: "7 June 2031",
    });
    expect(saved.text).toMatch(/"Moorings".*; its date comes with the layout, its line now the slide's own$/mu);
  });

  it("names the field to write where the deck's slides show the day by one", async () => {
    const file = await dated("Moorings.pptx", FIELD);
    const saved = await added(file, "date: 14 June 2031");
    expect(notWritten(saved.text)).toEqual([expect.stringMatching(/ line 5: not written: .*write `date: ⟦date⟧`/u)]);
    expect(dateOn(file, 3)).toBe("⟦date⟧");
  });
});

describe("the footer of the nearest slide", () => {
  const [DECK, OWN] = ["Rook tally · dusk", "Rook tally · dawn"];

  const newSlide = (file: string, name: string, title: string, foot: string | null): void =>
    writeFileSync(
      join(`${file}.ao`, "slides", `${name}.md`),
      `# slide · layout "Title Only"\ntitle: ${title}\n${foot === null ? "" : `footer: ${foot}\n`}`,
    );

  const setDeck = (file: string, footer: string): void => {
    const md = join(`${file}.ao`, "deck.md");
    writeFileSync(md, readFileSync(md, "utf8").replace(/^footer: .*$/mu, `footer: ${footer}`));
  };

  const ownFooter = (file: string, n: number, words: string): void =>
    edit(file, n, /^\{[a-z0-9]+\} footer · /u, (l) => l.replace(/: [^:]*$/u, `: ${words}`));

  /** A starter's deck whose slides 2 to 4 show deck.md's footer, but slide 2, whose own footer holds other words. */
  async function deck(): Promise<string> {
    const file = written("Rooks.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    setDeck(file, DECK);
    for (const [i, title] of ["Nests", "Twigs", "Fledglings"].entries()) newSlide(file, `0${i + 2}-x`, title, null);
    expect((await ao("save", file)).exit).toBe(0);
    ownFooter(file, 2, OWN);
    expect((await ao("save", file)).exit).toBe(0);
    return file;
  }

  const footerOn = (file: string, n: number): string | undefined =>
    /^\{[a-z0-9]+\} footer · .*: ([^:]*)$/mu.exec(readFileSync(slidePath(file, n), "utf8"))?.[1];

  /** What a save says of its new slides' footers, and which lines it does not write. */
  const saidOf = (text: string): string[] =>
    text.split("\n").flatMap((l) => [
      ...(/; (its footer .*)$/u.exec(l)?.slice(1) ?? []),
      ...(/: not written: (.*)$/u.exec(l)?.slice(1) ?? []),
    ]);

  it.each([
    ["deck.md's words", DECK, 0, DECK, `its footer "${DECK}"`],
  ])("answers a footer line of %s after a slide with a footer of its own", async (_, line, exit, shows, said) => {
    const file = await deck();
    newSlide(file, "02a", "Perches", line);
    const saved = await ao("save", file);
    expect({ exit: saved.exit, said: saidOf(saved.text), shows: [2, 3, 4].map((n) => footerOn(file, n)) }).toEqual({
      exit,
      said: [said],
      shows: [OWN, shows, DECK],
    });
  });
});

describe("lines the layout has no place for", () => {
  const KEPT = [
    "date · x 0.92 y 6.95 w 3.00 h 0.40: 2032-04-09",
    "footer · x 4.42 y 6.95 w 4.50 h 0.40: Saltmoor office",
  ];

  const NUMBER = "slide number · x 11.53 y 6.88 w 1.20 h 0.35: ⟦slide number⟧";

  const lineOf = (words: string): string => words.replace(/^(\w+) .*: /u, "$1: ");

  /** A new deck, and the layout theme.md lists with the placeholders `holds` starts. */
  async function deck(holds: string): Promise<{ readonly file: string; readonly layout: string }> {
    const file = written("Saltmoor.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    return { file, layout: new RegExp(`^- "([^"]+)": ${holds}`, "mu").exec(theme)?.[1] ?? "" };
  }

  const slide = (file: string, lines: readonly string[]): void =>
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), `${lines.join("\n")}\n`);

  const refused = (text: string): string[] => text.split("\n").filter((l) => l.includes(": not written: "));

  it("writes a new slide's date and footer lines in the save that adds it, and lets its number come", async () => {
    const { file, layout } = await deck("title, content · ");
    slide(file, [`# slide · layout "${layout}"`, "title: Oarlocks counted", "content:", "  Nine in the shed", ...KEPT, NUMBER]);
    expect(refused((await ao("save", file)).text)).toEqual([]);
    const now = readFileSync(slidePath(file, 2), "utf8");
    for (const l of KEPT) expect(now).toMatch(new RegExp(`^\\{\\w+\\} ${lineOf(l).replace(": ", " · .*: ")}$`, "mu"));
    expect(now.match(/^\{\w+\} slide number · .*⟦slide number⟧$/gmu)).toHaveLength(1);
  });

  it("keeps each refused line of a new slide as written, and the next save names the date and adds the footer", async () => {
    const { file, layout } = await deck("kicker, title, subtitle");
    slide(file, [`# slide · layout "${layout}"`, "title: Oarlocks counted", "subtitle: Nine in the shed", ...KEPT]);
    expect(refused((await ao("save", file)).text)).toHaveLength(2);
    const lines = readFileSync(slidePath(file, 2), "utf8").split("\n");
    expect(KEPT.map((l) => lines.includes(l))).toEqual([true, true]);
    const named = refused((await ao("save", file)).text);
    expect(named.map((l) => /line (\d+):/u.exec(l)?.[1])).toEqual([String(lines.indexOf(KEPT[0] ?? "") + 1)]);
    expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(/^\{\w+\} footer · .*: Saltmoor office$/mu);
  });
});

describe("a number no layout places", () => {
  /** The layout whose theme.md line reads `places`, by its placeholders and what it is for. */
  function layoutWith(file: string, places: string): string {
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const name = new RegExp(`^- "([^"]+)": ${places}`, "mu").exec(theme)?.[1];
    if (name === undefined) throw new Error(`no layout reads ${places}`);
    return name;
  }

  const notWritten = (text: string): string[] =>
    text.split("\n").filter((l) => l.includes(": not written: "));

  it("a slide number line on a new slide whose layout has no placeholders is told the layout has none", async () => {
    const file = written("Ketch.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const blank = layoutWith(file, "no placeholders · ");
    writeFileSync(
      join(`${file}.ao`, "slides/01a.md"),
      `# slide · layout "${blank}"\ntext box · x 1.00 y 1.00 w 8.00 h 0.60: ketch moorings\nslide number\n`,
    );
    const saved = await ao("save", file);
    expect(notWritten(saved.text)).toEqual([
      expect.stringMatching(
        new RegExp(`: not written: "slide number" is no placeholder of the layout "${blank}", which has none: leave this line out$`, "u"),
      ),
    ]);
  });
});

describe("in a deck that shows none", () => {
  /** A new deck with a second slide on the layout of a title and content, these lines under them, saved. */
  async function slideWith(...lines: string[]): Promise<{ readonly file: string; readonly text: string; readonly exit: number }> {
    const file = written("Lapwing count.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const layout = /^- "([^"]+)": title, content · [^·]* · one idea/mu.exec(theme)?.[1] ?? "";
    const slide = [`# slide · layout "${layout}"`, "title: Lapwing count", "content:", "  • Nine pairs", ...lines, ""];
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), slide.join("\n"));
    return { file, ...(await ao("save", file)) };
  }

  /** The words of slide 2's date place in the saved file, and whether the place has a box of its own. */
  function dateOf(file: string): string | null {
    const { deck, xml } = savedDeck(file);
    const slide = deck.slides[1];
    const place = (slide === undefined ? "" : xml(slide.part)).split("<p:sp>").find((s) => /<p:ph [^>]*type="dt"/u.test(s));
    if (place === undefined) return null;
    const words = [...place.matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((m) => m[1]).join("");
    return `${words}${/<a:off /u.test(place) ? " in a box of its own" : ""}`;
  }

  it("writes a new slide's date, footer and number lines with the slide", async () => {
    const { file, text, exit } = await slideWith("date: 14 March 2041", "footer: Lapwing count, spring", "slide number: 7");
    expect({ exit, foot: footOf(file)[1], date: dateOf(file), first: footOf(file)[0]?.footer }).toEqual({
      exit: 0,
      foot: { footer: "Lapwing count, spring", number: "field" },
      date: "14 March 2041",
      first: null,
    });
    expect(text).toContain(
      "Read otherwise than typed:\n- slides/01a.md line 7: `slide number: 7` is read as `slide number`, a field that counts itself",
    );
    expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(/^\{[a-z0-9]+\} date · .*: 14 March 2041$/mu);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });
});

describe("on a layout no slide uses", () => {
  /** The file with every part matching `name` through `edit`, which must change one. */
  function rewritten(file: string, name: RegExp, edit: (xml: string) => string): void {
    const o = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    if (!o.ok) throw new Error("the file does not open");
    const parts = packageParts(o.doc).flatMap((p) => {
      const x = name.test(p.name) ? partXml(o.doc, p.name) : undefined;
      return x?.ok === true && edit(x.xml.text) !== x.xml.text ? [{ part: p.name as PartName, text: edit(x.xml.text) }] : [];
    });
    if (parts.length === 0) throw new Error(`no part matching ${String(name)} changed`);
    const r = replaceParts(o.doc, parts);
    if (!r.ok) throw new Error("the parts were not replaced");
    writeFileSync(file, savePackage(r.doc));
  }

  /** The name of the layout in theme.md whose placeholders are `places`. */
  const layoutOf = (file: string, places: string): string =>
    new RegExp(`^- "([^"]+)": ${places} · `, "mu").exec(readFileSync(join(`${file}.ao`, "theme.md"), "utf8"))?.[1] ??
    "";

  /** A deck of two content slides with a footer, saved, its master's p:hf taken out, and opened. */
  async function stripped(number: boolean): Promise<string> {
    const file = written("Sallow ledger.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const deck = join(`${file}.ao`, "deck.md");
    writeFileSync(deck, readFileSync(deck, "utf8").replace(/^footer: *$/mu, "footer: Ostwick guild"));
    const content = layoutOf(file, "title, content");
    for (const [n, t] of [[2, "Sallow ledger"], [3, "Sallow tally"]] as const)
      writeFileSync(
        join(`${file}.ao`, "slides", `0${n}.md`),
        `# slide · layout "${content}"\ntitle: ${t}\ncontent:\n  • ${t} rows\n`,
      );
    expect((await ao("save", file)).exit).toBe(0);
    await ao("close", file);
    rewritten(file, /^\/ppt\/slideMasters\/slideMaster\d+\.xml$/u, (x) => x.replace(/<p:hf\b[^>]*\/>/u, ""));
    if (!number)
      rewritten(file, /^\/ppt\/slides\/slide\d+\.xml$/u, (x) =>
        x.replace(/<p:sp>(?:(?!<\/p:sp>).)*?<p:ph type="sldNum"(?:(?!<\/p:sp>).)*?<\/p:sp>/su, ""),
      );
    await ao("open", file);
    return file;
  }

  async function sides(file: string): Promise<string> {
    const pair = layoutOf(file, "title, left, right");
    writeFileSync(
      join(`${file}.ao`, "slides", "04.md"),
      `# slide · layout "${pair}"\ntitle: Pellam sides\nleft:\n  • Ferrule\nright:\n  • Tamping\n`,
    );
    expect((await ao("save", file)).exit).toBe(0);
    return readFileSync(slidePath(file, 4), "utf8");
  }

  it("gives a new slide on an unused layout the footer and number its siblings show", async () => {
    const file = await stripped(true);
    expect(readFileSync(slidePath(file, 3), "utf8")).toMatch(/ footer · .*: Ostwick guild$/mu);
    const made = await sides(file);
    expect(made).toMatch(/^\{[a-z0-9]+\} footer · .*: Ostwick guild$/mu);
    expect(made).toMatch(/^\{[a-z0-9]+\} slide number · /mu);
  });
});

describe("in a folder an older ao laid out", () => {
  it("a new slide's number line in a folder whose state names no layout's footers is not told its layout has none", async () => {
    const file = written("Ketch.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const state = join(`${file}.ao`, ".state", "deck-base.json");
    const { footers: _f, comes: _c, ...older } = JSON.parse(unsealedText(readFileSync(state))) as Record<string, unknown>;
    writeFileSync(state, `${JSON.stringify(older)}\n`);
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const content = /^- "([^"]+)": title, content · [^·]* · one idea/mu.exec(theme)?.[1] ?? "";
    writeFileSync(
      join(`${file}.ao`, "slides/01a.md"),
      [
        `# slide · layout "${content}"`,
        "title: ketch moorings",
        "slide number · x 11.53 y 6.88 w 1.20 h 0.35: ⟦slide number⟧",
        "",
      ].join("\n"),
    );
    const saved = await ao("save", file);
    const numbers = readFileSync(slidePath(file, 2), "utf8")
      .split("\n")
      .filter((l) => /^\{[a-z0-9]+\} slide number · /u.test(l));
    expect({
      said: saved.text.split("\n").filter((l) => l.includes(": not written: ")),
      numbers: numbers.length,
    }).toEqual({
      said: [
        "- slides/01a.md line 3: not written: a new slide's number, date and footer come from the nearest slide of its layout, or with none as the deck's master turns them on, never from a line: leave this line out; once the slide is saved, its file shows those it got",
      ],
      numbers: 1,
    });
  });
});
