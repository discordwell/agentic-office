// A new slide's date and footer lines, in a deck whose slides show neither, are the slide's own: written with the slide
// in one save, in its layout's places. A figure typed on its slide number's line is read as the number, a field that
// counts itself. A line with no words where none come with the slide is told to give them.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { footOf, savedDeck } from "./testing/foot.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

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

it("tells a date line with no words, where no date comes with the slide, to give them", async () => {
  const { file, text, exit } = await slideWith("date");
  const [said] = text.split("\n").filter((l) => l.includes(": not written: "));
  expect({ exit, said, date: dateOf(file) }).toEqual({
    exit: 1,
    said: expect.stringMatching(/^- slides\/01a\.md line 5: not written: .*: write `date: 4 May 2034`, or leave this line out$/u),
    date: null,
  });
});
