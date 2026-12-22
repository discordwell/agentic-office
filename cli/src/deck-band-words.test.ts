// Words drawn on a band of the slide that run past its foot are told what keeps them on it, never to leave it.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, type GPiece, writePptx } from "@agentic-office/bench/generator/pptx";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

describe("on their own band", () => {
  const EMU = 914_400;

  /** A full-width band 1.10 in tall at the slide's top, filled and wordless. */
  const band = `<p:sp><p:nvSpPr><p:cNvPr id="900" name="backdrop"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${Math.round(13.333 * EMU)}" cy="${Math.round(1.1 * EMU)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="0A2A4A"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr></p:sp>`;

  /** The slide's text box drawn on the band, behind it in the file, and grown with its words. */
  function onBand(xml: string): string {
    const at = xml.indexOf("Arno Vaskel");
    const start = xml.lastIndexOf("<p:sp>", at);
    const end = xml.indexOf("</p:sp>", at);
    let box = xml.slice(start, end).replace(/<a:normAutofit\/>|<a:noAutofit\/>/gu, "");
    box = /<a:bodyPr[^>]*\/>/u.test(box)
      ? box.replace(/<a:bodyPr([^>]*)\/>/u, "<a:bodyPr$1><a:spAutoFit/></a:bodyPr>")
      : box.replace("</a:bodyPr>", "<a:spAutoFit/></a:bodyPr>");
    return `${xml.slice(0, start)}${band}${box}${xml.slice(end)}`;
  }

  it("tells words that wrap past the foot of their band so, and not to move off it", async () => {
    const file = written("crew list.pptx", new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const blank = /^- "([^"]+)": no placeholders/mu.exec(theme)?.[1] ?? "";
    writeFileSync(
      join(`${file}.ao`, "slides/02.md"),
      `# slide · layout "${blank}"\ntext box · x 3.67 y 0.70 w 6.00 h 0.40: Arno Vaskel, Bel Tarrow, Cade Rusk\n`,
    );
    await ao("save", file);
    expect((await ao("close", file)).exit).toBe(0);
    writeFileSync(
      file,
      partsRewritten(readFileSync(file), (d) => [d.slides[1]?.part].filter((x) => x !== undefined), onBand),
    );
    expect((await ao("open", file)).exit).toBe(0);
    const words = /^\{[a-z0-9]+\} text box · .*Arno Vaskel/u;
    expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(/^\{[a-z0-9]+\} rectangle · x 0\.00 y 0\.00 w 13\.33 h 1\.10/mu);
    edit(file, 2, words, (l) => l.replace("Cade Rusk", "Cade Rusk, Dov Hesk, Esk Varne, Wenna Olley, Arno Vaskel the younger"));
    const saved = await ao("save", file);
    const told = saved.text.split("\n").filter((l) => l.includes("text box"));
    expect({
      pastFoot: told.some((l) => /past the foot of the band .* drawn on/u.test(l)),
      keeps: told.some((l) => /taller or a smaller size keeps/u.test(l)),
      moveOff: told.filter((l) => /moving it (?:down|up)|(?:down|up) \d+\.\d\d in clears it/u.test(l)),
    }).toEqual({ pastFoot: true, keeps: true, moveOff: [] });
  });
});

describe("on a lane beside another", () => {
  const lane = (name: string, y: number, rgb: string): GPiece => ({
    kind: "shape",
    name,
    geom: "rect",
    box: box(0.6, y, 12.1, 1.4),
    fill: { rgb },
  });

  /** Two lanes, one under the other, and a text box on the first whose words run onto the second. */
  const deck = (): Uint8Array =>
    writePptx({
      title: "Slip lanes",
      theme: {
        name: "Office",
        colors: {
          dk1: "000000",
          lt1: "FFFFFF",
          dk2: "44546A",
          lt2: "E7E6E6",
          accent1: "1F5C8A",
          accent2: "ED7D31",
          accent3: "A5A5A5",
          accent4: "FFC000",
          accent5: "5B9BD5",
          accent6: "70AD47",
          hlink: "0563C1",
          folHlink: "954F72",
        },
        major: "Calibri Light",
        minor: "Calibri",
      },
      sectionTitleSize: 40,
      slides: [
        {
          layout: "Title Only",
          pieces: [
            {
              kind: "shape",
              name: "Title 1",
              ph: { type: "title", idx: 0 },
              body: { paras: [{ runs: [{ text: "Slip lanes" }] }] },
            },
            lane("upper", 1.6, "DCE6F0"),
            lane("lower", 3.0, "F4E3C1"),
            {
              kind: "shape",
              name: "settle",
              textBox: true,
              box: box(6, 2.4, 2.6, 1.2),
              body: { paras: [{ runs: [{ text: "settle the slip overnight in the tank", size: 18 }] }] },
            },
          ],
        },
      ],
      charts: [],
      media: [],
    });

  it("names no taller lane for words that run past their lane's foot onto the next lane", async () => {
    const file = written("slip lanes.pptx", deck());
    expect((await ao("open", file)).exit).toBe(0);
    const slide = readFileSync(slidePath(file, 1), "utf8");
    const next = /^\{([a-z0-9]+)\} rectangle · x 0\.60 y 3\.00 /mu.exec(slide)?.[1];
    const line = slide.split("\n").find((l) => / text box · .*settle the slip/u.test(l)) ?? "";
    expect({
      pastFoot: /words run \d\.\d\d in past the foot of the band they are drawn on/u.test(line),
      keeps: /a smaller size keeps them on it/u.test(line),
      taller: /\bin taller, /u.test(line),
      onto: line.includes(`would run onto {${next ?? ""}}`),
    }).toEqual({ pastFoot: true, keeps: true, taller: false, onto: true });
  });
});

describe("a step box inside a lane", () => {
  const THEME = {
    name: "Office",
    colors: {
      dk1: "000000",
      lt1: "FFFFFF",
      dk2: "22304A",
      lt2: "E7E6E6",
      accent1: "1F4E79",
      accent2: "C55A11",
      accent3: "70AD47",
      accent4: "FFC000",
      accent5: "5B9BD5",
      accent6: "A5A5A5",
      hlink: "0563C1",
      folHlink: "954F72",
    },
    major: "Calibri",
    minor: "Calibri",
  };

  const words = (text: string, color?: string) => ({
    paras: [{ runs: [{ text, size: 11, ...(color === undefined ? {} : { color: { rgb: color } }) }] }],
    autofit: "none" as const,
  });

  const rect = (name: string, at: [number, number, number, number], fill: string, text?: string): GPiece => ({
    kind: "shape",
    name,
    box: box(...at),
    geom: "rect",
    fill: { rgb: fill },
    ...(text === undefined ? {} : { body: words(text, "FFFFFF") }),
  });

  const step = (name: string, x: number, y: number, text: string): GPiece => ({
    kind: "shape",
    name,
    box: box(x, y, 1.3, 0.6),
    geom: "roundRect",
    fill: { rgb: "FFFFFF" },
    line: { rgb: "1F6F78" },
    body: words(text),
  });

  /** A two-lane map: step 1 inside the upper band, step 2 across the bands' edge, step 3 on a panel holding words. */
  async function opened(): Promise<string> {
    const bytes = writePptx({
      title: "Taper line",
      theme: THEME,
      sectionTitleSize: 40,
      slides: [
        {
          layout: "Title Only",
          pieces: [
            { kind: "shape", name: "Title 1", ph: { type: "title", idx: 0 }, body: words("Taper line") },
            rect("Upper band", [1.6, 2.0, 11.0, 1.1], "EDEDED"),
            rect("Upper lane", [0.5, 2.0, 1.1, 1.1], "2B3F4A", "Ostrel"),
            rect("Lower band", [1.6, 3.1, 11.0, 1.1], "FAFAFA"),
            rect("Lower lane", [0.5, 3.1, 1.1, 1.1], "2B3F4A", "Vandry"),
            rect("Panel", [7.0, 4.6, 5.0, 2.0], "2B3F4A", "tallow notes: hang each taper overnight"),
            step("Step 1", 2.0, 2.25, "1 trim the wicks"),
            step("Step 2", 4.0, 2.8, "2 dip the tapers"),
            step("Step 3", 8.0, 5.6, "3 hang to set"),
          ],
        },
      ],
      charts: [],
      media: [],
    });
    const file = written("Taper line.pptx", bytes);
    if ((await ao("open", file)).exit !== 0) throw new Error("the deck does not open");
    return file;
  }

  /** The anchor of slide 1's piece whose line `find` matches, and the ⚑ lines under it. */
  function pieceOf(file: string, find: RegExp): { anchor: string; flags: string[] } {
    const lines = readFileSync(slidePath(file, 1), "utf8").split("\n");
    const at = lines.findIndex((l) => find.test(l));
    const under = lines.slice(at + 1);
    const end = under.findIndex((l) => !l.startsWith("  "));
    return {
      anchor: /^\{([a-z0-9]+)\}/u.exec(lines[at] ?? "")?.[1] ?? "",
      flags: under.slice(0, end).filter((l) => l.trimStart().startsWith("⚑")),
    };
  }

  const BAND = /^\{[a-z0-9]+\} rectangle · x 1\.60 y 2\.00 w 11\.00 h 1\.10/u;

  it("puts no overlap ⚑ on a step wholly inside its lane's wordless band", async () => {
    const file = await opened();
    const band = pieceOf(file, BAND).anchor;
    const first = pieceOf(file, /trim the wicks/u);
    expect(band).not.toBe("");
    expect(first.flags.filter((f) => f.includes(`{${band}}`))).toEqual([]);
    edit(file, 1, /trim the wicks/u, (l) => l.replace("x 2.00", "x 2.40"));
    const receipt = (await ao("save", file)).text;
    expect(receipt).toContain("1 change written");
    expect(pieceOf(file, /trim the wicks/u).flags.filter((f) => f.includes("overlapping"))).toEqual([]);
    expect(receipt).not.toContain(`{${first.anchor}} rounded rectangle: in front of`);
  });
});
