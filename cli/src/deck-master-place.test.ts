// A picture on the masters covers no title and no words, and the save says where it is clear and which slides do not
// draw it.
import { readdirSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { relationshipsPartOf } from "@agentic-office/service/core";
import type { Box } from "@agentic-office/types";
import { afterAll, describe, expect, test } from "vitest";
import { freePlace } from "@agentic-office/deck/free-place";
import { ao, edit, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { copied, removeCopies, written } from "./testing/files.ts";
import { deckOf, pointSlide, savedDeck } from "./testing/foot.ts";
import { framedSquarePng } from "./testing/png.ts";

const masterMd = (file: string): string => join(`${file}.ao`, "master.md");

const read = (file: string): string => readFileSync(masterMd(file), "utf8");

describe("a clear place", () => {
  afterAll(removeCopies);

  const LONG = "Van routes and depot hours this winter";

  const PLACE = /`x ([\d.]+) y ([\d.]+) w ([\d.]+) h ([\d.]+)` \((?:top|bottom) right\)/u;

  async function deck(...titles: string[]): Promise<string> {
    const file = await deckOf("depot.pptx", titles.map((t) => pointSlide(t)));
    writeFileSync(join(dirname(file), "logo.png"), framedSquarePng(40, 4, 35));
    return file;
  }

  /** The logo put on every master at the box, saved. */
  async function put(file: string, box: string): Promise<string> {
    const line = `picture · ${box}: logo.png\n  alt: Depot logo\n`;
    writeFileSync(masterMd(file), read(file).replace(/^## /mu, () => `${line}\n## `));
    const saved = await ao("save", file);
    expect(saved).toMatchObject({ exit: 0 });
    return saved.text;
  }

  const TITLE = "x 6.00 y 0.70 w 0.70 h 0.70";

  const inch = (v: number): number => v / 914_400;

  const meet = (a: Box, b: Box): boolean =>
    a.x < b.x + b.w && b.x < a.x + a.w && a.y < b.y + b.h && b.y < a.y + a.h;

  /** The boxes of the places and slide pieces a picture on the master stands among, and the picture's own. */
  function placed(file: string): { own: Box | undefined; others: Box[] } {
    const { deck: d } = savedDeck(file);
    const layouts = d.masters.flatMap((m) => m.layouts).filter((l) => d.slides.some((s) => s.layout === l.part));
    return {
      own: d.masters[0]?.shapes.find((p) => p.alt === "Depot logo")?.box,
      others: [
        ...layouts.flatMap((l) => l.placeholders.filter((p) => !["ftr", "dt"].includes(p.type)).flatMap((p) => p.box ?? [])),
        ...d.slides.flatMap((s) => s.pieces.map((p) => p.box)),
      ],
    };
  }

  test("a picture in the title's place no title reaches is noted with a clear place, which it then keeps", async () => {
    const file = await deck("Van routes", "Depot hours");
    const said = await put(file, TITLE);
    expect(said).toMatch(/It stands in the title place of the layouts? ".*", where longer words would run into it; it is clear/u);
    expect(said).not.toContain("⚑");
    const note = / {2}- it stands in the title place .*/u.exec(read(file))?.[0] ?? "";
    const [, ...box] = PLACE.exec(note) ?? [];
    expect(box).toHaveLength(4);
    const [x, y, w, h] = box;
    writeFileSync(masterMd(file), read(file).replace(/(\{\w+\} picture ".*?") · x .*/u, `$1 · x ${x} y ${y} w ${w} h ${h}`));
    const moved = await ao("save", file);
    expect(moved).toMatchObject({ exit: 0 });
    expect(moved.text).not.toContain("run into it");
    const { own, others } = placed(file);
    expect(own).toBeDefined();
    expect(others.filter((o) => own !== undefined && meet(own, o))).toEqual([]);
    expect(inch(own?.w ?? 0)).toBeGreaterThan(0.34);
  });

  test("a title that runs into it is a ⚑ in master.md and in the receipt, with a clear place, until one gives way", async () => {
    const file = await deck(LONG, "Depot hours");
    const said = await put(file, TITLE);
    const flag = / {2}⚑ the words of \{\w+\} on slide 2 run into it: it is clear on every slide at /u;
    expect(read(file)).toMatch(flag);
    expect(said).toMatch(/Faults new since ao open .*\n- master\.md line \d+ \{\w+\} picture ".*?": ⚑ the words of .*run into it/u);
    edit(file, 2, new RegExp(`\\} ${LONG}$`, "u"), (l) => l.replace(LONG, "Van routes"));
    const after = await ao("save", file);
    expect(after.text).not.toContain("run into it: ");
    expect(read(file)).not.toContain("⚑");
  });

  test("a picture past the slide's edge is a ⚑ with a clear place, not a logo every slide is said to draw", async () => {
    const file = await deck("Van routes", "Depot hours");
    const said = await put(file, "x 13.00 y 0.10 w 0.70 h 0.70");
    expect(said).toMatch(
      /- master\.md line \d+ \{\w+\} picture ".*?": ⚑ it runs 0\.37 in past the slide's right edge: it is clear on every slide at `x/u,
    );
    expect(said).toMatch(/Faults new since ao open .*\n- master\.md line \d+ .*0\.37 in past/u);
  });

  // A slide whose title fills the head but for its last inch, and whose body and foot fill the rest.
  const FULL = { w: 10, h: 5.63, left: 0.5, right: 9.5, foot: null };

  const taken = [
    { x: 0.3, y: 0.25, w: 9.4, h: 0.9 },
    { x: 0.02, y: 1.2, w: 9.96, h: 4.4 },
    { x: 0.02, y: 0.02, w: 8.9, h: 0.23 },
  ];

  test("no place is offered that only a logo too small to read has room in", () => {
    expect(freePlace({ w: 0.8, h: 0.35 }, { ...FULL, taken })).toBeNull();
    const strip = taken.map((b) => (b.h === 0.9 ? { ...b, y: 0.4, h: 0.75 } : b));
    expect(freePlace({ w: 0.8, h: 0.35 }, { ...FULL, taken: strip })).toBeNull();
  });
});

describe("what the save says", () => {
  afterAll(removeCopies);

  const MANY = join(import.meta.dirname, "testing/libreoffice-masters.pptx");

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
});

describe("on a slide that hides it", () => {
  afterAll(removeCopies);

  const read = (file: string, name: string): string => readFileSync(join(`${file}.ao`, name), "utf8");

  const onMasters = (file: string, text: string): void =>
    writeFileSync(join(`${file}.ao`, "master.md"), read(file, "master.md").replace(/^## /mu, () => `${text}\n\n## `));

  /** A deck of two slides on two layouts, the first hiding its master's pieces, opened with a logo on its master. */
  async function depot(name: string): Promise<string> {
    const made = await deckOf(name, [pointSlide("Van routes"), pointSlide("Depot hours")]);
    const file = written(
      `hidden ${name}`,
      partsRewritten(
        new Uint8Array(readFileSync(made)),
        (d) => d.slides.slice(0, 1).map((s) => s.layout),
        (xml) => xml.replace(/<p:sldLayout /u, '<p:sldLayout showMasterSp="0" '),
      ),
    );
    await ao("open", file);
    writeFileSync(join(dirname(file), "logo.png"), framedSquarePng(40, 4, 35));
    onMasters(file, "picture · x 10.40 y 6.80 w 0.50 h 0.50: logo.png\n  alt: Depot logo");
    expect(await ao("save", file)).toMatchObject({ exit: 0 });
    return file;
  }

  test("the words on a new slide's first line ask nothing on a layout that hides them, and else name the one that does", async () => {
    const file = await depot("tyres.pptx");
    const [hiding = "", other = ""] = [1, 2].map((n) => /layout "([^"]+)"/u.exec(readFileSync(slidePath(file, n), "utf8"))?.[1]);
    const typed = (name: string, layout: string, title: string): void =>
      writeFileSync(join(`${file}.ao`, "slides", name), `# slide · layout "${layout}" · hides the master's pieces\ntitle: ${title}\n`);
    typed("04a.md", hiding, "Night vans");
    const texts = (): string[] => readdirSync(join(`${file}.ao`, "slides")).map((f) => read(file, join("slides", f)));
    expect(await ao("save", file)).toMatchObject({ exit: 0 });
    expect(texts().filter((x) => /^# .* · hides the master's pieces\n[\s\S]*Night vans/u.test(x))).toHaveLength(1);
    typed("05a.md", other, "Day vans");
    const told = await ao("save", file);
    expect(told.text).toContain(`"hides the master's pieces" is its layout's to say: the layout "${hiding}" hides them, so name it on the slide's first line, or leave the words out`);
    expect(texts().filter((x) => x.includes("Day vans"))).toHaveLength(1);
  });
});
