// ao check on what is drawn over a page's words by its box and does not hide them: a signature's picture with no ground
// of its own, on a page of words and on a scan, a picture that fades out over a caption, a shape cut to its outline.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { textPdf } from "./testing/page-files.ts";
import { stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const SIDE = 40;
/** The bytes of a picture of 40 by 40 grey pixels, each as `of` its column and row says. */
const pixels = (of: (x: number, y: number) => number): string =>
  Array.from({ length: SIDE * SIDE }, (_, i) => String.fromCharCode(of(i % SIDE, Math.floor(i / SIDE)))).join("");
const image = (keys: string, data: string): string =>
  stream(`/Type /XObject /Sub#74ype /Image /Width ${SIDE} /Height ${SIDE} /ColorSpace /DeviceGray /BitsPerComponent 8${keys}`, data);

const SIGNED = words(72, 100, "Signed for the club by its secretary", "F1 10");
const DATED = words(72, 116, "on the date set out above", "F1 10");
/** The picture /Pen over both lines, its corners from the page's top left. */
const pen = (top = 84, bottom = 124): string => `q 200 0 0 ${bottom - top} 66 ${792 - bottom} cm /Pen Do Q`;

/** What ao check says of a page that draws `before`, then a picture as see-through as `mask` says, 0 for clear, on `keys`' page. */
async function findings(mask: (x: number, y: number) => number, before: readonly string[] = [SIGNED, DATED], draw = pen(), ground = 0): Promise<string[]> {
  const page = { lines: [], draw: [...before, draw].join("\n"), resources: " /XObject << /Pen 6 0 R /Scan 8 0 R >>" };
  const scan = image("", pixels((x, y) => ((y === 5 || y === 6) && x % 2 === 0 && x > 4 && x < 24 ? 20 : 236)));
  const { text } = await runAo(["check", written("Mooring deed.pdf", textPdf([page], "", [image(" /SMask 7 0 R", pixels(() => ground)), image("", pixels(mask)), scan]))], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

/** A pen's stroke across the picture, all beside it clear. */
const stroke = (x: number, y: number): number => (Math.abs(x - y) <= 1 ? 255 : 0);
const whole = (): number => 255;

describe("ao check on words with a picture over them", () => {
  it("says nothing where the picture is see-through at the words, and names them where it is not", async () => {
    expect(await findings(stroke)).toEqual([]);
    expect(await findings(whole, [SIGNED, DATED], pen(), 255)).toEqual([expect.stringContaining('"Signed for the club by its secr…" and "on the date set out above" lie under what is drawn over them')]);
  });

  it("tells the two apart on a scan too, whose words are its picture's", async () => {
    // The scan's row of letters stands at the row of words that its reader wrote unseen behind it.
    const scan = ["q 612 0 0 792 0 0 cm /Scan Do Q", `BT 3 Tr /F1 20 Tf 78 ${792 - 137} Td (Signed for the club by its secretary) Tj ET`];
    expect(await findings(stroke, scan, pen(90, 150))).toEqual([]);
    expect(await findings(whole, scan, pen(90, 150), 255)).toEqual([expect.stringContaining("under what is drawn over it")]);
  });

  it("says nothing of words under the edge of a picture that has faded out there, and names those it cuts", async () => {
    const faded = (_: number, y: number): number => (y < 20 ? 255 : 0);
    expect(await findings(faded, [DATED], pen(80, 113))).toEqual([]);
    expect(await findings(whole, [DATED], pen(80, 113))).toEqual([expect.stringContaining('"on the date set out above" is hidden in part')]);
  });

  it("says nothing of words beside a slanted shape whose box takes them in", async () => {
    // A corner's triangle, its long side from the top right to the bottom left, right of the words.
    expect(await findings(stroke, [SIGNED, DATED, "q 0.2 0.4 0.6 rg 560 760 m 560 560 l 40 560 l h f Q"], "")).toEqual([]);
  });
});

describe("ao check on words whose colour the page's list gives as white", () => {
  const LINE = words(72, 100, "Moorings open again in April", "F1 14");
  /** A blend from blue to red across the page, as a pattern to colour with. */
  const blend = "/Pattern << /P1 << /PatternType 2 /Shading << /ShadingType 2 /ColorSpace /DeviceRGB /Coords [72 0 300 0] /Extend [true true] /Function << /FunctionType 2 /Domain [0 1] /C0 [0 0 1] /C1 [1 0 0] /N 1 >> >> >> >>";
  const said = async (draw: string): Promise<string[]> => {
    const { text } = await runAo(["check", written("Season.pdf", textPdf([{ lines: ["Notice to members"], draw, resources: ` ${blend}` }]))], { PATH: "" });
    return text.split("\n").filter((l) => l.startsWith("- "));
  };

  it("says nothing of words a pattern colours, or that are drawn in outline", async () => {
    expect(await said(`q /Pattern cs /P1 scn ${LINE} Q`)).toEqual([]);
    expect(await said(`q 1 g 0 0 0.6 RG 0.8 w 2 Tr ${LINE} Q`)).toEqual([]);
  });

  it("names those that are white on the page's white", async () => {
    expect(await said(`q 1 g ${LINE} Q`)).toEqual([expect.stringContaining('"Moorings open again in April" is white on white')]);
  });
});
