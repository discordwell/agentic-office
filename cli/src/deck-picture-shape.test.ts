// A picture keeps its image's shape: turned as the phone was held, cropped as its line says, sized by one side, and
// judged by its ink.
import { copyFileSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { box, type GPiece, writePptx } from "@agentic-office/bench/generator/pptx";
import {
  DEFAULT_LIMITS,
  openPackage,
  partBytes,
  relationshipsOf,
} from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { afterEach, describe, expect, it } from "vitest";
import { jpegMeans } from "@agentic-office/deck/jpeg";
import { ao, edit, pieceAdded, reread, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { bandPng, framedSquarePng } from "./testing/png.ts";
import { deckPart, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const PICTURE = /^\{[a-z0-9]+\} picture /u;

describe("a photo stored on its side", () => {
  const PICTURES = new URL("testing/pictures/", import.meta.url).pathname;

  const HELD = Array.from({ length: 8 }, (_, i) => `held-${i + 1}.jpg`);

  const CODED = ["held-6-progressive.jpg", "held-8-restarts.jpg"];

  /** A new deck with the made-up photos beside it. */
  async function deck(): Promise<string> {
    const file = written("Breakwater.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    for (const f of [...HELD, ...CODED]) copyFileSync(join(PICTURES, f), join(dirname(file), f));
    return file;
  }

  /** The images slide 1 draws, its background first, then its pictures in order. */
  function images(file: string): Uint8Array[] {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    if (!opened.ok) throw new Error(opened.refusal.detail);
    const links = relationshipsOf(opened.doc, "/ppt/slides/slide1.xml" as PartName);
    return [...deckPart(file, "/ppt/slides/slide1.xml").matchAll(/r:embed="([^"]+)"/gu)].map(([, id]) => {
      const read = partBytes(opened.doc, links.find((r) => r.id === id)?.part ?? "");
      return read?.ok === true ? read.bytes : new Uint8Array();
    });
  }

  const NAMES = [
    ["red", 200, 60, 60],
    ["green", 60, 160, 80],
    ["blue", 60, 80, 190],
    ["yellow", 230, 210, 70],
  ] as const;

  /** The colour nearest each quarter of a JPEG, from its top left, across and down. */
  function quarters(b: Uint8Array): string[] {
    const mean = jpegMeans(b);
    return [[0.1, 0.1], [0.6, 0.1], [0.1, 0.6], [0.6, 0.6]].map(([x0 = 0, y0 = 0]) => {
      const rgb = mean?.({ x0, y0, x1: x0 + 0.3, y1: y0 + 0.3 })?.rgb ?? "000000";
      const seen = [0, 2, 4].map((i) => Number.parseInt(rgb.slice(i, i + 2), 16));
      const off = (n: (typeof NAMES)[number]): number => Math.hypot(...[n[1], n[2], n[3]].map((v, i) => v - (seen[i] ?? 0)));
      return [...NAMES].sort((a, c) => off(a) - off(c))[0]?.[0] ?? "";
    });
  }

  const UPRIGHT = ["red", "green", "blue", "yellow"];

  it("puts a photo on a slide upright however the phone was held, in a box of its upright proportions", async () => {
    const file = await deck();
    const all = [...HELD, ...CODED];
    all.forEach((f, i) => {
      const at = `x ${(0.5 + (i % 5) * 2.4).toFixed(2)} y ${i < 5 ? "1.80" : "4.40"} w 2.00 h 2.00`;
      pieceAdded(file, 1, `picture · ${at}: ${f}\n  alt: The breakwater, ${i + 1}`);
    });
    const saved = await ao("save", file);
    expect(saved.text).not.toMatch(/ot written/u);
    const slide = deckPart(file, "/ppt/slides/slide1.xml");
    const boxes = [...slide.matchAll(/<p:pic>.*?<a:ext cx="(\d+)" cy="(\d+)"/gsu)].map(([, w, h]) => Number(w) / Number(h));
    expect(boxes.map((r) => r.toFixed(2))).toEqual(all.map(() => "1.33"));
    const put = images(file);
    expect(put.map(quarters)).toEqual(all.map(() => UPRIGHT));
    const said = put.map((b) => Buffer.from(b).toString("latin1"));
    // Only the first, which needs no turn, is the file as it was.
    expect(said.map((s) => s.includes("Exif") || s.includes("Quillcam"))).toEqual(all.map((_, i) => i === 0));
    expect(await reread(file, 1)).not.toContain("stretched");
    for (const f of all) expect(readFileSync(join(dirname(file), f))).toEqual(readFileSync(join(PICTURES, f)));
  });

  it("turns a photo that takes another picture's place, and one a slide has as its background", async () => {
    const file = await deck();
    pieceAdded(file, 1, "picture · x 2.00 y 2.20 w 4.00 h 3.00: held-1.jpg\n  alt: The breakwater");
    await ao("save", file);
    edit(file, 1, / picture /u, (l) => `${l}: held-8.jpg`);
    const changed = await ao("save", file);
    expect(changed.text).not.toMatch(/ot written/u);
    expect(quarters(images(file)[0] ?? new Uint8Array())).toEqual(UPRIGHT);
    expect(await reread(file, 1)).not.toContain("stretched");

    edit(file, 1, /^# /u, (l) => `${l} · background held-3.jpg`);
    expect((await ao("save", file)).text).not.toMatch(/ot written/u);
    expect(quarters(images(file)[0] ?? new Uint8Array())).toEqual(UPRIGHT);
  });

  it("puts in as it is a photo whose coding it does not read", async () => {
    const file = await deck();
    const other = readFileSync(join(PICTURES, "held-6.jpg"));
    // A frame of arithmetic coding, where the file has one of Huffman's.
    other[other.indexOf(Buffer.from([0xff, 0xc0])) + 1] = 0xc9;
    writeFileSync(join(dirname(file), "other.jpg"), other);
    pieceAdded(file, 1, "picture · x 2.00 y 2.20 w 4.00 h 4.00: other.jpg\n  alt: The breakwater");
    await ao("save", file);
    expect(Buffer.compare(Buffer.from(images(file)[0] ?? []), other)).toBe(0);
  });
});

describe("a crop on its line", () => {
  /** A deck whose slide 1 takes pictures of `quay.png`, 120 by 80 pixels, `line` the first. */
  async function deck(line: string): Promise<string> {
    const file = written("Quay.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(join(dirname(file), "quay.png"), bandPng(120, 80, 40, 100));
    pieceAdded(file, 1, `${line}: quay.png\n  alt: The quay at low water`);
    const saved = await ao("save", file);
    expect(saved.text).not.toMatch(/ot written/u);
    return file;
  }

  const crop = (file: string): string => /<a:srcRect[^>]*>/u.exec(deckPart(file, "/ppt/slides/slide1.xml"))?.[0] ?? "";

  const typed = (file: string, find: RegExp | string, to: string): void => edit(file, 1, PICTURE, (l) => l.replace(find, to));

  const shown = async (file: string): Promise<string> => (await reread(file, 1)).split("\n").find((l) => PICTURE.test(l)) ?? "";

  it("puts a new picture in its whole box where its line says crop to fill, and by the part of it shown where it names sides", async () => {
    const filled = await deck("picture · x 2.00 y 2.20 w 3.00 h 3.00 · crop to fill");
    expect(crop(filled)).toBe('<a:srcRect l="16667" r="16667"/>');
    expect(await shown(filled)).toMatch(/ · x 2\.00 y 2\.20 w 3\.00 h 3\.00 · crop left 16\.7% right 16\.7%$/u);

    const half = await deck("picture · x 2.00 y 2.20 w 3.00 h 3.00 · crop: 0 0 50 0");
    expect(crop(half)).toBe('<a:srcRect r="50000"/>');
    expect(await shown(half)).toMatch(/ w 2\.25 h 3\.00 · crop right 50%$/u);
  });

  it("crops a picture as its line says, in the box the line has, and draws it whole again", async () => {
    const file = await deck("picture · x 2.00 y 2.20 w 3.00 h 2.00");
    typed(file, /w 3\.00 h 2\.00/u, "w 2.40 h 2.00 · crop left 15% right 5%");
    const cut = await ao("save", file);
    expect(cut.text).toMatch(/\} cropped: left 15% right 5%$/mu);
    expect(crop(file)).toBe('<a:srcRect l="15000" r="5000"/>');
    expect(await shown(file)).toMatch(/ w 2\.40 h 2\.00 · crop left 15% right 5%$/u);
    expect(await reread(file, 1)).not.toContain("stretched");

    typed(file, /crop .*$/u, "crop 0 25 0 25");
    await ao("save", file);
    expect(crop(file)).toBe('<a:srcRect t="25000" b="25000"/>');
    typed(file, /crop .*$/u, "no crop");
    expect((await ao("save", file)).text).not.toMatch(/ot written/u);
    expect(crop(file)).toBe("");
    expect(await reread(file, 1)).not.toMatch(/stretched|crop/u);
  });

  it("keeps the crop of a picture that is sized or whose line is typed again without it", async () => {
    const file = await deck("picture · x 2.00 y 2.20 w 3.00 h 3.00 · crop to fill");
    typed(file, /w 3\.00 h 3\.00 · crop .*$/u, "w 2.00 h 3.00");
    expect((await ao("save", file)).text).toMatch(/\} sized to w 2\.00 and h 2\.00 with it/u);
    expect(crop(file)).toBe('<a:srcRect l="16667" r="16667"/>');
  });
});

describe("one side changed", () => {
  /** A deck whose slide 1 holds a square image at x 2.00 y 2.20, `box` its sides. */
  async function deck(name: string, box: string): Promise<string> {
    const file = written(name, new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    writeFileSync(join(dirname(file), "jam.png"), framedSquarePng(80, 20, 60));
    pieceAdded(file, 1, "picture · x 2.00 y 2.20 w 3.00 h 3.00: jam.png\n  alt: Medlar jam");
    expect((await ao("save", file)).exit).toBe(0);
    if (box !== "w 3.00 h 3.00") {
      sides(file, box);
      expect((await ao("save", file)).exit).toBe(0);
    }
    return file;
  }

  const sides = (file: string, box: string): void =>
    edit(file, 1, PICTURE, (l) => l.replace(/w [\d.]+ h [\d.]+/u, box));

  const pictureNow = async (file: string): Promise<string> =>
    (await reread(file, 1)).split("\n").find((l) => PICTURE.test(l)) ?? "";

  it("gives a stretched picture the one side its line changes and keeps the other", async () => {
    const wide = await deck("Medlar jam wide.pptx", "w 7.50 h 3.00");
    sides(wide, "w 3.00 h 3.00");
    const s = await ao("save", wide);
    expect(s.exit).toBe(0);
    expect(s.text).toMatch(/\} sized to w 3\.00 h 3\.00$/mu);
    expect(await pictureNow(wide)).toContain("x 2.00 y 2.20 w 3.00 h 3.00");
    expect(await reread(wide, 1)).not.toContain("stretched");

    const flat = await deck("Medlar jam flat.pptx", "w 4.00 h 1.60");
    sides(flat, "w 4.00 h 4.00");
    expect((await ao("save", flat)).text).toMatch(/\} sized to w 4\.00 h 4\.00$/mu);
    expect(await pictureNow(flat)).toContain("x 2.00 y 2.20 w 4.00 h 4.00");
  });
});

describe("a picture turned on its slide", () => {
  const THEME = {
    name: "Office",
    colors: {
      ...{ dk1: "1B1F2A", lt1: "FFFFFF", dk2: "14304A", lt2: "E7E6E6", accent1: "1F4E79", accent2: "C55A11" },
      ...{ accent3: "70AD47", accent4: "FFC000", accent5: "5B9BD5", accent6: "A5A5A5" },
      ...{ hlink: "0563C1", folHlink: "954F72" },
    },
    major: "Calibri Light",
    minor: "Calibri",
  };

  const EMU = 914_400;

  type Turned = "itself" | "its group";

  /** A slide with a picture of an image twice as wide as high in a frame of w × h, turned by `degrees`, open. */
  async function deck(degrees: number, w: number, h: number, what: Turned): Promise<string> {
    const at = box(6 - w / 2, 3.5 - h / 2, w, h);
    const face: GPiece = { kind: "picture", name: "Face", alt: "The east face", box: at, media: 0 };
    const group: GPiece = { kind: "group", name: "Faces", box: at, children: [face] };
    const flat = writePptx({
      title: "Quarry",
      theme: THEME,
      sectionTitleSize: 40,
      charts: [],
      media: [{ w: 80, h: 40, bands: ["7FA3B5"], disc: "2E5266" }],
      slides: [{ layout: "Title Only", pieces: [titleOf("The east face"), what === "itself" ? face : group] }],
    });
    const piece = what === "itself" ? /(<p:pic>.*?<a:xfrm)/su : /(<p:grpSp>.*?<a:xfrm)/su;
    const file = written(
      "Quarry.pptx",
      partsRewritten(
        flat,
        (d) => (d.slides[0] === undefined ? [] : [d.slides[0].part]),
        (xml) => xml.replace(piece, `$1 rot="${degrees * 60_000}"`),
      ),
    );
    writeFileSync(join(dirname(file), "ledge.png"), bandPng(300, 300, 0, 300));
    expect((await ao("open", file)).exit).toBe(0);
    return file;
  }

  /** The picture's own frame in inches, its centre and what is cut off its image, in thousandths of a percent. */
  function drawn(file: string): Record<string, unknown> {
    const pic = /<p:pic>.*?<\/p:pic>/su.exec(deckPart(file, "/ppt/slides/slide1.xml"))?.[0] ?? "";
    const n = (find: RegExp): number => Math.round((Number(find.exec(pic)?.[1]) / EMU) * 100) / 100;
    const [x, y, w, h] = [n(/<a:off x="(\d+)"/u), n(/<a:off [^>]*y="(\d+)"/u), n(/<a:ext cx="(\d+)"/u), n(/<a:ext [^>]*cy="(\d+)"/u)];
    return { w, h, middle: [x + w / 2, y + h / 2], cut: /<a:srcRect ([^/]*)\/>/u.exec(pic)?.[1] ?? "" };
  }

  const AT = { middle: [6, 3.5] };

  const set = (file: string, how: (l: string) => string): void => edit(file, 1, /^ *\{\w+\} picture /u, how);

  describe.each<[number, Turned]>([
    [90, "itself"],
    [30, "itself"],
    [350, "itself"],
    [90, "its group"],
  ])("a picture turned by %i degrees, %s", (degrees, what) => {
    it("shows a new image at its own proportions, cropped to its frame", async () => {
      const file = await deck(degrees, 4, 2, what);
      set(file, (l) => `${l}: ledge.png`);
      const s = await ao("save", file);
      expect(s.exit, s.text).toBe(0);
      expect(drawn(file)).toEqual({ w: 4, h: 2, ...AT, cut: 't="25000" b="25000"' });
    });

    it("is said to be stretched only where it is", async () => {
      const flag = (file: string): boolean => readFileSync(slidePath(file, 1), "utf8").includes("stretched");
      expect(flag(await deck(degrees, 4, 2, what))).toBe(false);
      expect(flag(await deck(degrees, 4, 3, what))).toBe(true);
    });
  });
});

describe("a clear margin past the slide's edge", () => {
  /**
   * A deck whose slide 2 holds a 2 × 2 in picture at y `y`, ink in its lower 30% alone, in front of a text box at
   * y 0.05 to 0.35 in under its frame.
   */
  async function deck(name: string, y: string): Promise<string> {
    const file = written(name, new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    writeFileSync(join(dirname(file), "crest.png"), bandPng(300, 300, 210, 300));
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const only = /^- "([^"]+)": title · /mu.exec(theme)?.[1] ?? "";
    writeFileSync(
      join(`${file}.ao`, "slides/02.md"),
      [
        `# slide · layout "${only}"`,
        "title: Backers of the spring count",
        "text box · x 1.00 y 0.05 w 2.00 h 0.30: Harl Trust",
        `picture · x 1.00 y ${y} w 2.00 h 2.00: crest.png`,
        "  alt: Harl Trust crest",
        "",
      ].join("\n"),
    );
    await ao("save", file);
    // Its picture and box are laid over other words on purpose, which a close names once in place of closing.
    expect((await ao("close", file, "--discard")).exit).toBe(0);
    expect((await ao("open", file)).exit).toBe(0);
    return readFileSync(slidePath(file, 2), "utf8");
  }

  /** The ⚑ lines under the picture's line of its frame past an edge or over the text box. */
  const pictureFlags = (text: string): string[] => {
    const lines = text.split("\n");
    const k = lines.findIndex((l) => /^\{[a-z0-9]+\} picture /u.test(l));
    const rest = lines.slice(k + 1);
    const end = rest.findIndex((l) => !l.startsWith("  "));
    return (end < 0 ? rest : rest.slice(0, end)).filter((l) => /^ {2}⚑ (?:.* past the slide's|in front of text box)/u.test(l));
  };

  it("flags no edge or overlap of a picture whose frame runs past the top edge and whose ink lies inside", async () => {
    const text = await deck("Spring count.pptx", "-1.00");
    expect(text).toMatch(/^\{[a-z0-9]+\} picture .* · drawn 1\.00 in past the top edge; its ink at x 1\.00 y 0\.40 /mu);
    expect(pictureFlags(text)).toEqual([]);
  });
});
