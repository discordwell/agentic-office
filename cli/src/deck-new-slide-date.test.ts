// A new slide's date line on a deck whose slides show a typed date: a line of the words the other slides show asks what
// comes with the slide, as its footer's and slide number's lines do; one of other words is written into the new slide's
// own date and no other's. Where the slides show the day by a field, a line of words is told how to write the field.
// The decks are python-pptx's (testing/python-pptx-notes.py), a date placed on each "Title and Content" slide.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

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

const notWritten = (text: string): string[] => text.split("\n").filter((l) => l.includes(": not written: "));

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

it("writes a date line of other words into the new slide's date alone", async () => {
  const file = await dated("Moorings.pptx", TYPED);
  const saved = await added(file, "date: 14 June 2031 & after");
  expect({ exit: saved.exit, not: notWritten(saved.text), dates: [2, 3, 5].map((n) => dateOn(file, n)) }).toEqual({
    exit: 0,
    not: [],
    dates: ["7 June 2031", "14 June 2031 & after", "7 June 2031"],
  });
  expect(saved.text).toMatch(/"Moorings".*; its date "14 June 2031 & after"$/mu);
});

it("names the field to write where the deck's slides show the day by one", async () => {
  const file = await dated("Moorings.pptx", FIELD);
  const saved = await added(file, "date: 14 June 2031");
  expect(notWritten(saved.text)).toEqual([expect.stringMatching(/ line 5: not written: .*write `date: ⟦date⟧`/u)]);
  expect(dateOn(file, 3)).toBe("⟦date⟧");
});
