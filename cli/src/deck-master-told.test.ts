// What a save says after it put a picture on the slide masters: which slides draw it, which do not and why, where a
// slide draws a piece of its own over it, and which slides hold the same picture already.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterAll, expect, test } from "vitest";
import { relationshipsPartOf } from "@agentic-office/service/core";
import { ao, pieceAdded } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { copied, removeCopies, written } from "./testing/files.ts";
import { deckOf, pointSlide, savedDeck } from "./testing/foot.ts";
import { framedSquarePng } from "./testing/png.ts";

afterAll(removeCopies);

const MANY = join(import.meta.dirname, "testing/libreoffice-masters.pptx");
const masterMd = (file: string): string => join(`${file}.ao`, "master.md");
const read = (file: string): string => readFileSync(masterMd(file), "utf8");
const image = (file: string, name: string, to = 35): void =>
  writeFileSync(join(dirname(file), name), framedSquarePng(40, 4, to));
const line = (at: string, name = "logo.png", alt = "Depot logo"): string =>
  `picture · ${at}: ${name}\n  alt: ${alt}\n`;
/** Clear of every place, left of the slide number. */
const LINE = line("x 10.60 y 6.80 w 0.50 h 0.50");

/** The save of `text` put above the first `##`; its receipt's lines on the masters. */
async function put(file: string, text: string): Promise<string[]> {
  writeFileSync(masterMd(file), read(file).replace(/^## /mu, () => `${text}\n## `));
  return told(await ao("save", file));
}
function told(saved: { exit: number; text: string }): string[] {
  expect(saved).toMatchObject({ exit: 0 });
  const lines = saved.text.split("\n");
  const at = lines.findIndex((l) => l.startsWith("What the slide masters draw"));
  const rest = at < 0 ? [] : lines.slice(at + 1);
  const end = rest.findIndex((l) => !l.startsWith("- "));
  return rest.slice(0, end < 0 ? undefined : end).map((l) => l.replace(/\{[a-z0-9]+\}/gu, "{}"));
}

/** A new deck of a cover and the slides; `cover` rewrites the cover's layout. */
async function deck(slides: readonly string[], cover?: (xml: string) => string): Promise<string> {
  const made = await deckOf("made.pptx", slides);
  const bytes = new Uint8Array(readFileSync(made));
  const file = written(
    "depot.pptx",
    cover === undefined
      ? bytes
      : partsRewritten(bytes, (d) => d.slides.slice(0, 1).map((s) => s.layout), cover),
  );
  expect(await ao("open", file)).toMatchObject({ exit: 0 });
  image(file, "logo.png");
  image(file, "mark.png", 30);
  return file;
}
const hides = (xml: string): string => xml.replace(/<p:sldLayout /u, '<p:sldLayout showMasterSp="0" ');
const coverOf = (file: string): string => {
  const { deck: d } = savedDeck(file);
  return d.masters.flatMap((m) => m.layouts).find((l) => l.part === d.slides[0]?.layout)?.name ?? "";
};

test("a picture on the one master names every slide, and one added later", async () => {
  const file = await deck([pointSlide("Van routes"), pointSlide("Depot hours")]);
  expect(await put(file, LINE)).toEqual([
    '- "Depot logo" {} is on the slide master: all 3 slides draw it, and a slide added later does too',
  ]);
});

test("a slide whose layout hides the master's pieces is named with the layout, which stays as it is", async () => {
  const file = await deck([pointSlide("Van routes"), pointSlide("Depot hours")], hides);
  const cover = coverOf(file);
  const [said] = await put(file, LINE);
  expect(said).toContain(
    `slides 2-3 draw it, and a slide added later does too, but on the layout "${cover}". Slide 1 does not: its layout "${cover}" hides the master's pieces; a picture line in its own file puts one there`,
  );
  const { deck: d } = savedDeck(file);
  const layout = d.masters.flatMap((m) => m.layouts).find((l) => l.name === cover);
  expect(layout?.showMasterShapes).toBe(false);
});

test("a slide's own picture over it is named, and the same picture pasted on a slide is one to delete", async () => {
  const slides = [pointSlide("Van routes"), pointSlide("Depot hours"), pointSlide("Winter tyres")];
  const file = await deck(slides);
  pieceAdded(file, 3, line("x 0.20 y 6.80 w 0.50 h 0.50"));
  pieceAdded(file, 4, line("x 10.50 y 6.70 w 0.70 h 0.70", "mark.png", "A tyre"));
  expect(await ao("save", file)).toMatchObject({ exit: 0 });
  const [said] = await put(file, LINE);
  expect(said).toContain("all 4 slides draw it");
  expect(said).toContain("On slide 4 the slide's own picture lies over it ({})");
  expect(said).toContain(
    "Slide 3 holds the same picture of its own ({}): delete that line, or two draw at once",
  );
});

test("a picture on one master of several names the slides the others keep without it; one deleted, those that drew it", async () => {
  const file = copied(MANY, "masters.pptx");
  await ao("open", file);
  image(file, "logo.png");
  const head = /^## master "(.+?)".* · slides? ([\d, -]+)$/mu.exec(read(file));
  const [label, slides] = [head?.[1] ?? "", head?.[2] ?? ""];
  writeFileSync(masterMd(file), `${read(file)}\n## master "${label}"\n${LINE}`);
  const [said] = told(await ao("save", file));
  expect(said).toMatch(new RegExp(`is on the slide master "${label}": slides? ${slides} draws? it\\. Slide`, "u"));
  expect(said).toMatch(/ does not: its master ".+?" does not hold it, and a line above the first `##` of master\.md/u);
  writeFileSync(masterMd(file), read(file).replace(/^\{[a-z0-9]+\} picture .*\n {2}alt: Depot logo\n/mu, ""));
  expect(told(await ao("save", file))).toEqual([
    `- {} is off the slide master: slide${/[,-]/u.test(slides) ? "s" : ""} ${slides} ${/[,-]/u.test(slides) ? "draw" : "draws"} it no more`,
  ]);
});

test("a picture a layout holds already is said to draw twice, with the layouts that hold it", async () => {
  const made = await deck([pointSlide("Van routes"), pointSlide("Depot hours")]);
  pieceAdded(made, 2, line("x 0.20 y 6.80 w 0.50 h 0.50"));
  expect(await ao("save", made)).toMatchObject({ exit: 0 });
  const { deck: d, xml } = savedDeck(made);
  const slide = d.slides[1];
  const pic = /<p:pic>.*?<\/p:pic>/su.exec(slide === undefined ? "" : xml(slide.part))?.[0] ?? "";
  const media = slide?.pieces.find((p) => p.kind === "picture")?.picture?.media ?? "";
  const file = written(
    "held.pptx",
    partsRewritten(
      new Uint8Array(readFileSync(made)),
      () => (slide === undefined ? [] : [slide.layout, relationshipsPartOf(slide.layout)]),
      (text, part) =>
        part === slide?.layout
          ? text.replace("</p:spTree>", `${pic.replace(/r:embed="\w+"/u, 'r:embed="rId90"')}</p:spTree>`)
          : text.replace(
              "</Relationships>",
              `<Relationship Id="rId90" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="..${media.replace("/ppt", "")}"/></Relationships>`,
            ),
    ),
  );
  await ao("open", file);
  image(file, "logo.png");
  const [said] = await put(file, LINE);
  expect(said).toContain(
    `Slides 2-3 draw the same picture from the layout "Title and Content" already: two draw at once there unless this line goes from master.md`,
  );
});
