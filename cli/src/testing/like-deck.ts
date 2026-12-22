// A deck for the tests of a new deck in another's look: a master with a band and words of its own, a footer and slide
// numbers on its slides, and on them, in its notes, sections, custom show, chart data and properties, words that are
// the old deck's alone.
import { rmSync } from "node:fs";
import { DEFAULT_LIMITS, openPackage, packageParts, partBytes } from "@agentic-office/service/core";
import { box, writePptx, type GPiece } from "@agentic-office/bench/generator/pptx";
import { readFileSync } from "node:fs";
import { partsRewritten } from "./decks.ts";
import { written } from "./files.ts";
import { contentOf, titleOf } from "./small-deck.ts";

/** Words the old deck holds on its slides, notes, sections, show, chart and properties, none on its master. */
export const OLD_WORDS = [
  "Pelican ferries",
  "Winter timetable",
  "Crossings lost to fog",
  "Bolsover pier",
  "Foghorn log",
  "Thank the harbour pilots",
  "Opening chapter",
  "Skippers only",
] as const;

const place = (name: string, type: "ftr" | "sldNum", idx: number, text: string): GPiece => ({
  kind: "shape",
  name,
  ph: { type, idx },
  body: { paras: [{ runs: [{ text, ...(type === "sldNum" ? { field: "slidenum" as const } : {}) }] }] },
});
const foot = (n: number): GPiece[] => [
  place("Footer Placeholder 8", "ftr", 11, "Bolsover pier"),
  place("Slide Number Placeholder 9", "sldNum", 12, String(n)),
];

const EMU = 914_400;
const onMaster = (id: number, name: string, y: number, words: string): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr userDrawn="1"/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="${Math.round(y * EMU)}"/><a:ext cx="${4 * EMU}" cy="${Math.round(EMU / 4)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:schemeClr val="accent2"/></a:solidFill></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p>${words === "" ? "" : `<a:r><a:rPr lang="en-GB" sz="1000"/><a:t>${words}</a:t></a:r>`}</a:p></p:txBody></p:sp>`;

/** That deck's bytes: a cover, a slide of points and one with a chart. */
export function oldDeck(): Uint8Array {
  const bytes = writePptx({
    title: "Pelican ferries",
    theme: {
      name: "Quay",
      colors: {
        ...{ dk1: "1B1F2A", lt1: "FFFFFF", dk2: "0B3C49", lt2: "E8F1F2", accent1: "0B7A75", accent2: "D7C9AA" },
        ...{ accent3: "7B2D26", accent4: "F0F3F5", accent5: "19535F", accent6: "A5A5A5" },
        ...{ hlink: "0563C1", folHlink: "954F72" },
      },
      major: "Georgia",
      minor: "Calibri",
    },
    sectionTitleSize: 40,
    slides: [
      { layout: "Title Slide", pieces: [titleOf("Pelican ferries")], notes: ["Thank the harbour pilots"] },
      {
        layout: "Title and Content",
        pieces: [titleOf("Winter timetable"), contentOf(["Crossings lost to fog", "Two boats a day"]), ...foot(2)],
      },
      {
        layout: "Title and Content",
        pieces: [titleOf("Foghorn log"), { kind: "chart", name: "Chart 4", box: box(1, 2, 8, 4), chart: 0 }, ...foot(3)],
      },
    ],
    sections: [{ name: "Opening chapter", slides: [0, 1, 2] }],
    customShows: [{ name: "Skippers only", slides: [0, 2] }],
    charts: [{ title: "Foghorn log", categories: ["Bolsover pier"], series: [{ name: "Winter timetable", values: [4] }] }],
    media: [],
    footerStyles: true,
  });
  const drawn = partsRewritten(
    bytes,
    (d) => d.masters.map((m) => m.part),
    (xml) => xml.replace(/<p:sp>/u, `${onMaster(701, "Band", 7.2, "")}${onMaster(702, "Stamp", 0.1, "Season 2024")}<p:sp>`),
  );
  return partsRewritten(drawn, (d) => [d.part], (xml) =>
    xml.replace(/<p:presentation /u, '<p:presentation firstSlideNum="7" ').replace(
      /<p:notesSz [^>]*\/>/u,
      (s) => `${s}<p:modifyVerifier algorithmName="SHA-512" hashData="AAAA" saltData="AAAA" spinValue="100000"/>`,
    ),
  );
}

/** Every part of a deck's file by its name, as its bytes read as text. */
export function partTexts(file: string): Map<string, string> {
  const o = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!o.ok) throw new Error(o.refusal.detail);
  return new Map(
    packageParts(o.doc).map((p) => {
      const b = partBytes(o.doc, p.name);
      return [p.name, b?.ok === true ? Buffer.from(b.bytes).toString("utf8") : ""] as const;
    }),
  );
}

/** A path in a folder of its own where no file stands yet. */
export function freeFile(name: string): string {
  const file = written(name, new Uint8Array());
  rmSync(file);
  return file;
}
