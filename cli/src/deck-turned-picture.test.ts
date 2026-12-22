// A picture turned on its slide, by a right angle or by any other: its image is cropped and fitted to the frame's own
// sides, which the turn leaves as they are, not to the box around its turned corners, so it is drawn at its own
// proportions, and one that is drawn so is not said to be stretched.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { box, writePptx, type GPiece } from "@agentic-office/bench/generator/pptx";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { bandPng } from "./testing/png.ts";
import { deckPart, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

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

  it("is cropped to fill its frame, and drawn whole in it", async () => {
    const file = await deck(degrees, 4, 1, what);
    set(file, (l) => `${l} · crop to fill`);
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(drawn(file)).toEqual({ w: 4, h: 1, ...AT, cut: 't="25000" b="25000"' });
    set(file, (l) => l.replace(/ · crop [^·]*?(?= · |$)/u, " · no crop"));
    const t = await ao("save", file);
    expect(t.exit, t.text).toBe(0);
    // Alone on its slide, it is centred across the content area, as an upright one is.
    expect(drawn(file)).toMatchObject({ w: 2, h: 1, cut: "" });
  });

  it("is said to be stretched only where it is", async () => {
    const flag = (file: string): boolean => readFileSync(slidePath(file, 1), "utf8").includes("stretched");
    expect(flag(await deck(degrees, 4, 2, what))).toBe(false);
    expect(flag(await deck(degrees, 4, 3, what))).toBe(true);
  });
});
