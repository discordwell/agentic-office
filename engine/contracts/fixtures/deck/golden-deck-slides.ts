// The five SlideViews of the golden deck projection (golden-deck.ts), with their minted anchors.
import { emu, type ClassId } from "@agentic-office/types";
import type { SlideView } from "../../src/deck/projection.ts";
import {
  a,
  ARIAL,
  box,
  bulletUnit,
  CALIBRI,
  file,
  fit,
  GEORGIA,
  para,
  piece,
  textUnit,
} from "./golden-deck-parts.ts";

const TITLE = box(0.92, 0.4, 11.5, 1.45);
const title = (anchor: string, n: number, text: string) =>
  piece({
    anchor,
    label: "title",
    placeholder: "title",
    box: TITLE,
    fit: fit(anchor, n, "fits", 0.83, 1.45, [GEORGIA], 1),
    units: [textUnit(text)],
    file: file("sp", 2, "Title 1", { type: "title", idx: 0 }),
  });
const notes = (anchor: string, paragraphs: readonly (readonly [string, string])[] = []) => ({
  anchor: a(anchor),
  paragraphs: paragraphs.map(([an, text]) => para(an, text)),
});
const slide = (
  s: Omit<SlideView, "anchor" | "hidden" | "transition"> & {
    readonly anchor: string;
    readonly transition?: string;
  },
): SlideView => ({
  ...s,
  anchor: a(s.anchor),
  hidden: false,
  transition: s.transition ?? null,
});
function callout(
  n: number,
  slideNo: number,
  ids: readonly [string, string, string],
  y: number,
  text: string,
) {
  return piece({
    anchor: ids[0],
    label: 'group "Callout"',
    klass: "callout",
    box: box(9.2, y, 3.4, 1.1),
    children: [
      piece({
        anchor: ids[1],
        label: "rounded rectangle",
        box: box(9.2, y, 3.4, 1.1),
        file: file("sp", n + 1, `Rounded Rectangle ${n}`),
      }),
      piece({
        anchor: ids[2],
        label: "text box",
        box: box(9.35, y + 0.2, 3.1, 0.7),
        fit: fit(ids[2], slideNo, "fits", 0.36, 0.7, [CALIBRI], 1),
        units: [textUnit(text)],
        file: file("sp", n + 2, `TextBox ${n + 1}`),
      }),
    ],
    file: file("grpSp", n, "Callout"),
  });
}

export const SLIDE_1: SlideView = slide({
  anchor: "gc19bv",
  number: 1,
  layout: "Title Slide",
  section: "Why",
  pieces: [
    piece({
      anchor: "3th8q1",
      label: "title",
      placeholder: "title",
      klass: "cover.title",
      box: box(1.67, 2.15, 10, 1.6),
      fit: fit("3th8q1", 1, "fits", 0.97, 1.6, [GEORGIA], 1),
      units: [textUnit("FY27 stormwater rate briefing")],
      file: file("sp", 2, "Title 1", { type: "ctrTitle", idx: 0 }),
    }),
    piece({
      anchor: "r8s433",
      label: "subtitle",
      placeholder: "subtitle",
      box: box(1.67, 3.9, 10, 1.1),
      fit: fit("r8s433", 1, "fits", 0.53, 1.1, [CALIBRI], 1),
      units: [textUnit("Tolvey County Public Works · Council work session, 14 October 2026")],
      file: file("sp", 3, "Subtitle 2", { type: "subTitle", idx: 1 }),
    }),
  ],
  notes: notes("ngd013"),
});
export const SLIDE_2: SlideView = slide({
  anchor: "nkeq2y",
  number: 2,
  layout: "Two Content",
  section: "Why",
  pieces: [
    title("pkka1z", 2, "Why rates change"),
    piece({
      anchor: "2wn9cs",
      label: "left",
      placeholder: "left",
      box: box(0.92, 2, 5.67, 4.76),
      fit: fit("2wn9cs", 2, "fits", 2.86, 4.76, [CALIBRI], 6),
      units: [
        bulletUnit([
          para("j77x8s", "Pipes installed in the 1960s are failing", 1, "•"),
          para("ee9ynj", "38 breaks in FY26, up from 21", 2, "◦"),
          para("52xx5p", "State permit adds monitoring in 2027", 1, "•"),
          para("3e5npe", "The fee has not changed since 2019", 1, "•"),
        ]),
      ],
      file: file("sp", 3, "Content Placeholder 2", { type: "obj", idx: 1 }),
    }),
    piece({
      anchor: "4cyxc2",
      label: 'picture "Culvert photo"',
      placeholder: "right",
      box: box(6.75, 2, 5.67, 3.78),
      alt: "Collapsed culvert on Mill Road",
      facts: ["cropped to the frame"],
      file: file("pic", 4, "Culvert photo", { type: "obj", idx: 2 }),
    }),
    ...(
      [
        ["rt8hyp", "Icon pipes", 6.9, 6.05, 5],
        ["gdq2e9", "Icon basins", 7.95, 6.1, 6],
        ["t6cs5w", "Icon staff", 9.2, 6.02, 7],
      ] as const
    ).map(([anchor, name, x, y, id]) =>
      piece({
        anchor,
        label: `picture "${name}"`,
        box: box(x, y, 0.7, 0.7),
        file: file("pic", id, name),
      }),
    ),
  ],
  notes: notes("hdjpk4"),
});
export const SLIDE_3: SlideView = slide({
  anchor: "6a9hez",
  number: 3,
  layout: "Title and Content",
  section: "Why",
  pieces: [
    title("h9eced", 3, "What the fee pays for"),
    piece({
      anchor: "p16t22",
      label: "content",
      placeholder: "content",
      box: box(0.92, 2, 11.5, 4.76),
      fit: fit("p16t22", 3, "fits", 2.16, 4.76, [CALIBRI], 3),
      units: [
        bulletUnit([
          para("4n0md3", "Pipe replacement, 4.2 miles a year", 1, "•"),
          para("h50ryk", "Two new detension basins", 1, "•"),
          para("krk1dy", "Permit compliance staff", 1, "•"),
        ]),
      ],
      file: file("sp", 3, "Content Placeholder 2", { type: "obj", idx: 1 }),
    }),
    callout(4, 3, ["cdtxct", "06yd3k", "w4gb7t"], 5.6, "Up 12% since 2022"),
  ],
  notes: notes("rt2nrg", [
    ["4xxqee", "Pipe miles come from the FY26 asset plan."],
    ["2kt7nf", "Basin sites are in the capital plan, page 14."],
  ]),
});
const CELLS = [
  ["p9nj6q", "42dae7", "qb30gx", "2jag6y"],
  ["bkwfx7", "n06qdj", "e8bt2p", "rg537n"],
  ["2g6wxj", "bt85wx", "m6rc42", "bjgk9a"],
  ["jtpf84", "rfed5r", "bw8f02", "919tqp"],
] as const;
export const SLIDE_4: SlideView = slide({
  anchor: "8t0cqf",
  number: 4,
  layout: "Title and Content",
  section: "Costs and next steps",
  pieces: [
    piece({
      anchor: "hhrv5n",
      label: "title",
      placeholder: "title",
      box: TITLE,
      fit: fit("hhrv5n", 4, "fits", 0.9, 1.45, [ARIAL], 1),
      flags: [
        {
          flag: "departs",
          departure: {
            kind: "look_differs",
            at: a("hhrv5n"),
            klass: "title" as ClassId,
            diffs: [
              { prop: "face", value: "Arial", classValue: "heading font" },
              { prop: "sizePt", value: "40", classValue: "36" },
            ],
          },
        },
      ],
      units: [textUnit("Costs by fund")],
      file: file("sp", 2, "Title 1", { type: "title", idx: 0 }),
    }),
    piece({
      anchor: "j6915k",
      label: "table 4 × 4",
      placeholder: "content",
      box: box(0.92, 2.6, 11.5, 2.4),
      flags: [
        {
          flag: "departs",
          departure: {
            kind: "place_differs",
            at: a("j6915k"),
            place: box(0.92, 2, 11.5, 4.76),
            box: box(0.92, 2.6, 11.5, 2.4),
          },
        },
      ],
      table: [
        ["Fund", "FY26", "FY27", "Change"],
        ["Water", "$1.92M", "$2.05M", "6.8%"],
        ["Sewer", "$3.10M", "$3.31M", "6.8%"],
        ["Storm", "$0.84M", "$0.95M", "13.1%"],
      ],
      tableAnchors: CELLS,
      file: file("graphicFrame", 3, "Table 2", { type: "obj", idx: 1 }),
    }),
    piece({
      anchor: "pakf9j",
      label: "text box",
      box: box(0.92, 6.7, 6, 0.4),
      fit: fit("pakf9j", 4, "fits", 0.36, 0.4, [CALIBRI], 1),
      units: [textUnit("Source: Finance memo 26-118")],
      file: file("sp", 5, "TextBox 4"),
    }),
    piece({
      anchor: "8vnxnc",
      label: "text box",
      box: box(13.6, 1, 2.4, 0.6),
      flags: [{ flag: "off_slide", side: "right", by: emu(2.67), wholly: true }],
      units: [textUnit("Draft: numbers not final")],
      file: file("sp", 6, "TextBox 5"),
    }),
  ],
  notes: notes("fekqqw"),
});
export const SLIDE_5: SlideView = slide({
  anchor: "a8k3z8",
  number: 5,
  layout: "Two Content",
  section: "Costs and next steps",
  transition: "fade",
  pieces: [
    title("syek1z", 5, "Next steps"),
    piece({
      anchor: "g0k1mz",
      label: "left",
      placeholder: "left",
      box: box(0.92, 2, 5.67, 4.76),
      fit: { ...fit("g0k1mz", 5, "overflows", 5.14, 4.76, [CALIBRI], 11), why: null },
      flags: [{ flag: "overflows", by: emu(0.38), needs: emu(5.14) }],
      units: [
        bulletUnit(
          (
            [
              ["kp3bdw", "Council vote on 28 October"],
              ["n65ekq", "Public notice mailed by 15 November"],
              [
                "v20ryb",
                "New rate takes effect 1 April 2027, after the second reading and the thirty-day notice period",
              ],
              ["pb2ntt", "Appeals open for 30 days after the first bill"],
              ["jyrv5h", "Report to council on revenue after six months"],
            ] as const
          ).map(([an, text]) => para(an, text, 1, "•")),
        ),
      ],
      facts: ["autofit off", "builds one bullet at a time"],
      file: file("sp", 3, "Content Placeholder 2", { type: "obj", idx: 1 }),
    }),
    piece({
      anchor: "s1h53c",
      label: 'chart, clustered column, "Fee revenue by year", 2 series × 4 years',
      placeholder: "right",
      box: box(6.75, 2, 5.67, 4.76),
      alt: "Fee revenue by year",
      file: file("graphicFrame", 4, "Chart 3", { type: "obj", idx: 2 }),
      chart: {
        type: "clustered column",
        title: "Fee revenue by year",
        axes: [
          { axis: "category", title: null },
          { axis: "value", title: null },
        ],
        legend: null,
        categories: ["FY24", "FY25", "FY26", "FY27"],
        categoryCount: 4,
        series: [
          { name: "Billed", values: ["4.1", "4.3", "4.5", "5"], count: 4, labels: [] },
          { name: "Collected", values: ["3.9", "4.1", "4.4", "4.8"], count: 4, labels: [] },
        ],
        moreSeries: 0,
        data: { from: "none" },
        readOnly: null,
      },
    }),
    {
      ...callout(5, 5, ["swj2eh", "v1peqz", "dzh6vd"], 5.95, "Vote 28 October"),
      flags: [{ flag: "overlaps", other: a("s1h53c"), w: emu(3.22), h: emu(0.81), covers: false }],
    },
  ],
  notes: notes("2b8z4t", [["0crcjm", "Bring the mailing proof to the meeting."]]),
});
