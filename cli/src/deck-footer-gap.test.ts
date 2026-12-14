// Body text that ends less than 0.1 in above a slide's footer, date or slide-number placeholder, without reaching into
// it: ao look names the slide, the text, the placeholder and the gap, and asks for room; not text well clear of the
// footers, nor text that runs into them, which the fit's overlap check names. A stand-in soffice draws.
import { afterEach, describe, expect, it } from "vitest";
import { box, writePptx, type GPiece } from "@agentic-office/bench/generator/pptx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { drawing } from "./testing/toc.ts";

afterEach(removeCopies);

/** The footers' row: the generator's master sets the three placeholders 6.95 in down, 0.4 in high. */
const FOOT_Y = 6.95;

const foot = (
  name: string,
  type: "dt" | "ftr" | "sldNum",
  idx: number,
  x: number,
  text: string,
): GPiece => ({
  kind: "shape",
  name,
  ph: { type, idx },
  box: box(x, FOOT_Y, 3, 0.4),
  body: { paras: [{ runs: [type === "sldNum" ? { text, field: "slidenum" } : { text }] }] },
});

/** A slide of two lines of text whose box ends `bottom` in down, set to its foot, over the three footers. */
const slide = (n: number, bottom: number): { layout: "Blank"; pieces: GPiece[] } => ({
  layout: "Blank",
  pieces: [
    {
      kind: "shape",
      name: "Rota",
      textBox: true,
      box: box(0.92, bottom - 1.2, 11.5, 1.2),
      body: {
        anchor: "b",
        paras: [
          { runs: [{ text: "Seed trays go out once the last frost has passed", size: 20 }] },
          { runs: [{ text: "Cold frames stay shut on windy nights", size: 20 }] },
        ],
      },
    },
    foot("Date 2", "dt", 10, 0.92, "March 2027"),
    foot("Footer 3", "ftr", 11, 4.42, "Potting shed rota"),
    foot("Number 4", "sldNum", 12, 9.42, String(n)),
  ],
});

/**
 * Three slides: text whose box ends 0.02 in into the footers' row, so its last line, over the box's 0.05 in inset,
 * ends about 0.03 in above them; text ending 0.4 in above them; and text that runs into them.
 */
const shedDeck = (): Uint8Array =>
  writePptx({
    title: "Shed rota",
    theme: {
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
      major: "Cambria",
      minor: "Calibri",
    },
    sectionTitleSize: 40,
    slides: [slide(1, FOOT_Y + 0.02), slide(2, FOOT_Y - 0.4), slide(3, FOOT_Y + 0.2)],
    charts: [],
    media: [],
    footerStyles: true,
  });

describe("body text that ends just above a slide's footers", () => {
  it("is named by ao look with the gap; text clear of them or running into them is not", async () => {
    const file = written("Shed rota.pptx", shedDeck());
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const look = await runAo(["look", file], drawing([["1"], ["2"], ["3"]]));
    expect(look.exit).toBe(0);
    const said = look.text.split("\n").filter((l) => /ends \d+\.\d\d in above its/u.test(l));
    expect(said).toHaveLength(1);
    const m =
      /^- slide 1: the text of "Seed trays go out once the .*" ends (\d+\.\d\d) in above its (date|footer|slide number), without touching it: leave 0\.1 in or more there/u.exec(
        said[0] ?? "",
      );
    expect(m).not.toBeNull();
    expect(Number(m?.[1])).toBeLessThan(0.1);
  });
});
