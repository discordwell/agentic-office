// One slide of a ruled table and a titled chart, whose lines' width and whose title's weight a test gives or leaves
// unsaid, as decks from PowerPoint and other tools do.
import type { PartName } from "@agentic-office/types";
import { box, writePptx } from "@agentic-office/bench/generator/pptx";
import { partsRewritten } from "./decks.ts";
import { COLORS } from "./notes-deck.ts";

const BLACK = '<a:solidFill><a:srgbClr val="000000"/></a:solidFill>';
const EDGES = ["left", "right", "top", "bottom", "insideH", "insideV"];

interface Said {
  /** The width in EMU of each line of the table's style and of the line under its first cell. */
  readonly width: number | null;
  /** Whether the chart's title is bold. */
  readonly weight: boolean | null;
  /** The chart's title takes the words of a cell, so it has no run of its own. */
  readonly fromCell?: boolean;
}

export function ruledDeck({ width, weight, fromCell = false }: Said): Uint8Array {
  const w = width === null ? "" : ` w="${width}"`;
  const b = weight === null ? "" : ` b="${weight ? 1 : 0}"`;
  const plain = writePptx({
    title: "Raku",
    theme: { name: "Office", colors: COLORS, major: "Calibri", minor: "Calibri" },
    sectionTitleSize: 40,
    slides: [
      {
        layout: "Blank",
        pieces: [
          { kind: "table", name: "Table 1", box: box(0.8, 0.8, 5, 2), rows: [["Ware", "Saggars"], ["Raku", "14"], ["Slipware", "9"]] },
          { kind: "chart", name: "Chart 2", box: box(6.8, 0.8, 5.5, 4), chart: 0 },
        ],
      },
    ],
    charts: [{ title: "Saggars by ware", categories: ["Raku", "Slipware"], series: [{ name: "Saggars", values: [14, 9] }] }],
    media: [],
  });
  const lines = EDGES.map((e) => `<a:${e}><a:ln${w}>${BLACK}</a:ln></a:${e}>`).join("");
  const styled = partsRewritten(plain, () => ["/ppt/tableStyles.xml" as PartName], (x) =>
    x.replace("<a:tcBdr/>", `<a:tcBdr>${lines}</a:tcBdr>`),
  );
  const ruled = partsRewritten(styled, (d) => d.slides.map((s) => s.part), (x) =>
    x.replace("<a:tcPr/>", `<a:tcPr><a:lnB${w}>${BLACK}</a:lnB></a:tcPr>`),
  );
  const taken = "<c:tx><c:strRef><c:f>Sheet1!$B$1</c:f><c:strCache><c:ptCount val=\"1\"/><c:pt idx=\"0\"><c:v>Saggars by ware</c:v></c:pt></c:strCache></c:strRef></c:tx>";
  const titled = (x: string): string =>
    fromCell
      ? x.replace(/<c:tx>.*?<\/c:tx>/su, () => taken)
      : x.replace(/(<c:title>.*?<a:rPr\b)/su, `$1${b}`);
  if (b === "" && !fromCell) return ruled;
  return partsRewritten(ruled, (d) => d.kept.flatMap((k) => (k.kind === "chart" ? [k.part] : [])), titled);
}
