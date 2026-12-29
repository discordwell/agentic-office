// Small decks for the tests of read and change, written by the bench's generator, and a slide's XML read back.
import { DEFAULT_LIMITS, openPackage, packageParts, partBytes, partXml, relationshipsOf, replaceParts, savePackage } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { box, writePptx, type GDeck, type GPiece, type GRun, type GSlide } from "@agentic-office/bench/generator/pptx";

const THEME: GDeck["theme"] = {
  name: "Harbour",
  colors: {
    ...{ dk1: "1B1F2A", lt1: "FFFFFF", dk2: "14304A", lt2: "E7E6E6", accent1: "1F4E79", accent2: "C55A11" },
    ...{ accent3: "70AD47", accent4: "FFC000", accent5: "5B9BD5", accent6: "A5A5A5" },
    ...{ hlink: "0563C1", folHlink: "954F72" },
  },
  major: "Calibri Light",
  minor: "Calibri",
};

export const deckOf = (slides: readonly GSlide[], more: Partial<Pick<GDeck, "charts" | "media" | "sections">> = {}): Uint8Array =>
  writePptx({ title: "Harbour plan", theme: THEME, sectionTitleSize: 40, charts: [], media: [], ...more, slides });

type Look = Omit<GRun, "text">;
export const title = (text: string, look: Look = {}): GPiece => ({
  kind: "shape",
  name: "Title 1",
  ph: { type: "title", idx: 0 },
  body: { paras: [{ runs: [{ text, ...look }] }] },
});
/** The content placeholder, a paragraph for each entry: its runs, or its words, two spaces before them for each level. */
export const content = (paras: readonly (string | readonly GRun[])[], look: Look = {}): GPiece => ({
  kind: "shape",
  name: "Content 2",
  ph: { type: "body", idx: 1 },
  body: {
    paras: paras.map((p) =>
      typeof p === "string"
        ? { runs: [{ text: p.trimStart(), ...look }], level: 1 + (p.length - p.trimStart().length) / 2 }
        : { runs: p },
    ),
  },
});
/** The content placeholder whose words are drawn at `scale` percent, as PowerPoint shrinks them to fit. */
export const shrunk = (lines: readonly string[], scale: number): GPiece => ({
  kind: "shape",
  name: "Content 2",
  ph: { type: "body", idx: 1 },
  body: { paras: lines.map((text) => ({ runs: [{ text }] })), autofit: "shrink", fontScale: scale },
});
export const textBox = (name: string, y: number, text: string, look: Look = {}): GPiece => ({
  kind: "shape",
  name,
  textBox: true,
  box: box(1, y, 7, 0.6),
  body: { paras: [{ runs: [{ text, ...look }] }] },
});

/** A plan of a harbour: a title with items and notes, a table, a chart with a picture and a text box. */
export const harbour = (): Uint8Array =>
  deckOf(
    [
      { layout: "Title and Content", pieces: [title("What changes"), content(["Fees rise by 3%", "  For boats over 8 m", [{ text: "Winter " }, { text: "storage", bold: true }, { text: " stays free" }]])], notes: ["Say why the fees rise.", "Thank the crew."] },
      {
        layout: "Title Only",
        pieces: [
          title("Fees by boat"),
          { kind: "table", name: "Fees", box: box(1, 2, 6, 1.6), rows: [["Boat", "2026", "2027"], ["Gig", "120", "124"], ["Yawl", "180", "185"]] },
        ],
        hidden: true,
      },
      {
        layout: "Title Only",
        pieces: [
          title("Visitors"),
          { kind: "chart", name: "Boats", box: box(1, 2, 5, 4), chart: 0 },
          { kind: "picture", name: "Quay", box: box(6.5, 2, 2, 1.5), media: 0, alt: "Boats at the quay" },
          textBox("Source", 6, "Counted at the gate"),
        ],
        transition: "fade",
      },
    ],
    {
      charts: [{ title: "Boats a quarter", categories: ["Q1", "Q2", "Q3"], series: [{ name: "Boats", values: [12, 30, 44] }, { name: "Guests", values: [40, 85, 120] }] }],
      media: [{ w: 80, h: 60, bands: ["1F4E79", "FFC000"] }],
      sections: [{ name: "Plan", slides: [0, 1] }, { name: "Counts", slides: [2] }],
    },
  );

/** The deck with the XML of one of its parts as `edit` makes it. */
export function withPart(file: Uint8Array, name: string, edit: (xml: string) => string): Uint8Array {
  const opened = openPackage(file, DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const xml = partsOf(file).get(name) ?? "";
  const next = edit(xml);
  if (next === xml) throw new Error(`${name} stays as it was`);
  const made = replaceParts(opened.doc, [{ part: name as PartName, text: next }]);
  if (!made.ok) throw new Error(made.refusal.detail);
  return savePackage(made.doc);
}

/** The deck with this workbook behind a chart of it. */
export function withBook(file: Uint8Array, chart: string, workbook: Uint8Array): Uint8Array {
  const r = openPackage(file, DEFAULT_LIMITS, ["presentation"]);
  const part = r.ok ? relationshipsOf(r.doc, chart as PartName).find((x) => x.type.endsWith("/package"))?.part : undefined;
  const made = r.ok && part != null ? replaceParts(r.doc, [{ part, bytes: workbook }]) : null;
  if (made?.ok !== true) throw new Error("the chart has no workbook");
  return savePackage(made.doc);
}

/** The bytes of a part of a deck's file. */
export function bytesOf(file: Uint8Array, name: string): Uint8Array {
  const opened = openPackage(file, DEFAULT_LIMITS, ["presentation"]);
  const read = opened.ok ? partBytes(opened.doc, name) : undefined;
  if (read?.ok !== true) throw new Error(`no part ${name}`);
  return read.bytes;
}

/** The parts of a deck's file by name, "/ppt/slides/slide1.xml": XML as its text, another part as its bytes, one letter each. */
export function partsOf(file: Uint8Array): Map<string, string> {
  const opened = openPackage(file, DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  return new Map(
    packageParts(opened.doc).map((p) => {
      const read = partXml(opened.doc, p.name);
      const kept = partBytes(opened.doc, p.name);
      return [p.name as string, read?.ok === true ? read.xml.text : kept?.ok === true ? Buffer.from(kept.bytes).toString("latin1") : ""] as const;
    }),
  );
}

const RELS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
/** The deck with parts put in: each by its name with its XML, its type, and the part whose relationship names it. */
export function withParts(file: Uint8Array, parts: readonly { readonly part: string; readonly xml: string; readonly type: string; readonly of: string; readonly rel: string; readonly id: string }[]): Uint8Array {
  const opened = openPackage(file, DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const had = partsOf(file);
  const texts = new Map<string, string>(parts.map((p) => [p.part, p.xml]));
  for (const p of parts) {
    const rels = `${p.of.replace(/([^/]+)$/u, "_rels/$1")}.rels`;
    const [types, own] = [texts.get("/[Content_Types].xml") ?? had.get("/[Content_Types].xml") ?? "", texts.get(rels) ?? had.get(rels) ?? ""];
    texts.set("/[Content_Types].xml", types.replace("</Types>", `<Override PartName="${p.part}" ContentType="${p.type}"/></Types>`));
    texts.set(rels, own.replace("</Relationships>", `<Relationship Id="${p.id}" Type="${p.rel.includes(":") ? p.rel : `${RELS}/${p.rel}`}" Target="${p.part}"/></Relationships>`));
  }
  const made = replaceParts(opened.doc, [...texts].map(([part, text]) => ({ part: part as PartName, text })));
  if (!made.ok) throw new Error(made.refusal.detail);
  return savePackage(made.doc);
}

const P188 = "http://schemas.microsoft.com/office/powerpoint/2018/8/main";
const PC = "http://schemas.microsoft.com/office/powerpoint/2013/main/command";
const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
/** The harbour's plan with a comment of the newer kind on the title of its first slide, with one answer. */
export function commented(): Uint8Array {
  const words = (text: string): string => `<p188:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-GB"/><a:t>${text}</a:t></a:r></a:p></p188:txBody>`;
  const who = 'authorId="{11111111-1111-1111-1111-111111111111}" created="2027-05-04T09:00:00.000"';
  const id = /<p:cNvPr id="(\d+)" name="Title 1"/u.exec(partsOf(harbour()).get("/ppt/slides/slide1.xml") ?? "")?.[1] ?? "";
  const file = withParts(harbour(), [
    {
      part: "/ppt/comments/modernComment_100_0.xml",
      xml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<p188:cmLst xmlns:a="${A}" xmlns:r="${RELS}" xmlns:p188="${P188}"><p188:cm id="{22222222-2222-2222-2222-222222222222}" ${who}><ac:deMkLst xmlns:ac="http://schemas.microsoft.com/office/drawing/2013/main/command"><pc:docMk xmlns:pc="${PC}"/><pc:sldMk xmlns:pc="${PC}" cId="0" sldId="256"/><ac:spMk id="${id}" creationId="{00000000-0000-0000-0000-000000000000}"/></ac:deMkLst><p188:replyLst><p188:reply id="{33333333-3333-3333-3333-333333333333}" ${who}>${words("It is agreed")}</p188:reply></p188:replyLst>${words("Is this agreed?")}</p188:cm></p188:cmLst>`,
      type: "application/vnd.ms-powerpoint.comments+xml",
      of: "/ppt/slides/slide1.xml",
      rel: "http://schemas.microsoft.com/office/2018/10/relationships/comments",
      id: "rIdC1",
    },
    {
      part: "/ppt/authors.xml",
      xml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<p188:authorLst xmlns:a="${A}" xmlns:r="${RELS}" xmlns:p188="${P188}"><p188:author id="{11111111-1111-1111-1111-111111111111}" name="Ann Teal" initials="AT" userId="Ann Teal" providerId="None"/></p188:authorLst>`,
      type: "application/vnd.ms-powerpoint.authors+xml",
      of: "/ppt/presentation.xml",
      rel: "http://schemas.microsoft.com/office/2018/10/relationships/authors",
      id: "rIdA1",
    },
  ]);
  return withPart(file, "/ppt/slides/slide1.xml", (xml) => xml.replace("</p:sld>", `<p:extLst><p:ext uri="{6950BFC3-D8DA-4A85-94F7-54DA5524770B}"><p188:commentRel xmlns:p188="${P188}" r:id="rIdC1"/></p:ext></p:extLst></p:sld>`));
}

/** The harbour's plan with a SmartArt diagram on its first slide: "Spring" with "Tar the hull" under it, and "Autumn". */
export function diagrammed(): Uint8Array {
  const DGM = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
  const DSP = "http://schemas.microsoft.com/office/drawing/2008/diagram";
  const words = (text: string, look = ""): string => `<a:p><a:r><a:rPr lang="en-GB"${look}/><a:t>${text}</a:t></a:r></a:p>`;
  const point = (id: string, text: string): string => `<dgm:pt modelId="{${id}}"><dgm:prSet phldrT="[Text]"/><dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/>${words(text)}</dgm:t></dgm:pt>`;
  const shown = (id: string, of: string): string => `<dgm:pt modelId="{${id}}" type="pres"><dgm:prSet presAssocID="{${of}}" presName="node"/><dgm:spPr/></dgm:pt>`;
  const link = (id: string, from: string, to: string, at: number, type = ""): string => `<dgm:cxn modelId="{${id}}"${type} srcId="{${from}}" destId="{${to}}" srcOrd="${type === "" ? at : 0}" destOrd="${type === "" ? 0 : at}"/>`;
  const PRES = ' type="presOf"';
  const data =
    `<dgm:dataModel xmlns:dgm="${DGM}" xmlns:a="${A}"><dgm:ptLst><dgm:pt modelId="{D0}" type="doc"/>${point("A1", "Spring")}${point("A2", "Tar the hull")}${point("B1", "Autumn")}${shown("S1", "A1")}${shown("S2", "B1")}</dgm:ptLst>` +
    `<dgm:cxnLst>${link("L1", "D0", "A1", 0)}${link("L2", "D0", "B1", 1)}${link("L3", "A1", "A2", 0)}${link("L4", "A1", "S1", 0, PRES)}${link("L5", "A2", "S1", 1, PRES)}${link("L6", "B1", "S2", 0, PRES)}</dgm:cxnLst><dgm:bg/><dgm:whole/>` +
    `<dgm:extLst><a:ext uri="http://schemas.microsoft.com/office/drawing/2008/diagram"><dsp:dataModelExt xmlns:dsp="${DSP}" relId="rIdD2"/></a:ext></dgm:extLst></dgm:dataModel>`;
  const shape = (id: string, paras: string): string => `<dsp:sp modelId="{${id}}"><dsp:spPr/><dsp:txBody><a:bodyPr/><a:lstStyle/>${paras}</dsp:txBody></dsp:sp>`;
  const drawing = `<dsp:drawing xmlns:dsp="${DSP}" xmlns:a="${A}"><dsp:spTree>${shape("S1", words("Spring", ' sz="2400" b="1"') + words("Tar the hull", ' sz="1600"'))}${shape("S2", words("Autumn", ' sz="2400" b="1"'))}</dsp:spTree></dsp:drawing>`;
  const file = withParts(harbour(), [
    { part: "/ppt/diagrams/data1.xml", xml: data, type: "application/vnd.openxmlformats-officedocument.drawingml.diagramData+xml", of: "/ppt/slides/slide1.xml", rel: "diagramData", id: "rIdD1" },
    { part: "/ppt/diagrams/drawing1.xml", xml: drawing, type: "application/vnd.ms-office.drawingml.diagramDrawing+xml", of: "/ppt/slides/slide1.xml", rel: "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing", id: "rIdD2" },
  ]);
  const frame = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="40" name="Seasons"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="914400" y="4572000"/><a:ext cx="4572000" cy="1371600"/></p:xfrm><a:graphic><a:graphicData uri="${DGM}"><dgm:relIds xmlns:dgm="${DGM}" xmlns:r="${RELS}" r:dm="rIdD1"/></a:graphicData></a:graphic></p:graphicFrame>`;
  return withPart(file, "/ppt/slides/slide1.xml", (xml) => xml.replace("</p:spTree>", `${frame}</p:spTree>`));
}
