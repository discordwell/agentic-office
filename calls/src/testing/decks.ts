// Small decks for the tests of compare and join: ao's own new deck with slides of a test's own boxes, written by hand as
// PresentationML, and a part of a deck read back or rewritten.
import {
  CONTENT_TYPES_PART,
  DEFAULT_LIMITS,
  openPackage,
  packageParts,
  partXml,
  pptxStarter,
  replaceParts,
  savePackage,
  XML_DECLARATION,
  type PartEdit,
} from "@agentic-office/service/core";
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";

const NS =
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const INCH = 914_400;

export const run = (text: string, props = ""): string => `<a:r>${props === "" ? "" : `<a:rPr ${props}`}<a:t>${text}</a:t></a:r>`;
/** A paragraph of plain words, or of runs. */
export const para = (text: string, props = ""): string => `<a:p>${props}${text.startsWith("<") ? text : run(text)}</a:p>`;
const body = (paras: readonly string[]): string => `<a:bodyPr/><a:lstStyle/>${paras.map((p) => (p.startsWith("<a:p>") ? p : para(p))).join("")}`;
/** Inches in the file's unit, which has no fractions. */
const emu = (inches = 0): number => Math.round(inches * INCH);
const xfrm = ([x, y, w, h]: readonly number[], tag = "a"): string => `<${tag}:xfrm><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></${tag}:xfrm>`;

export interface Shape {
  readonly id: number;
  readonly name?: string;
  readonly at?: readonly [x: number, y: number, w: number, h: number];
  readonly words?: readonly string[];
  /** A placeholder's attributes: `type="title"`. */
  readonly ph?: string;
  /** What stands in its a:spPr after its shape. */
  readonly look?: string;
}
export const shape = ({ id, name = `Box ${id}`, at, words = [""], ph, look = "" }: Shape): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr>${ph === undefined ? "" : `<p:ph ${ph}/>`}</p:nvPr></p:nvSpPr>` +
  `<p:spPr>${at === undefined ? "" : `${xfrm(at)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>`}${look}</p:spPr><p:txBody>${body(words)}</p:txBody></p:sp>`;
export const title = (words: string): string => shape({ id: 2, name: "Title 1", ph: 'type="title"', words: [words] });
/** The slide's list, in the layout's place for it. */
export const bullets = (...words: readonly string[]): string => shape({ id: 3, name: "Content 2", ph: 'idx="1"', words });
export const picture = (id: number, rel: string, at: Shape["at"], alt = "A boat at its berth"): string =>
  `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="Picture ${id}" descr="${alt}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="${rel}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xfrm(at ?? [1, 1, 2, 1])}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;
export const table = (id: number, rows: readonly (readonly string[])[], wide = 2): string => {
  const cols = rows[0] ?? [];
  const cell = (text: string): string => `<a:tc><a:txBody>${body([text])}</a:txBody><a:tcPr/></a:tc>`;
  return (
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="Table ${id}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>${xfrm([1, 2, cols.length * wide, rows.length * 0.4], "p")}` +
    `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid>${cols.map(() => `<a:gridCol w="${emu(wide)}"/>`).join("")}</a:tblGrid>` +
    `${rows.map((r) => `<a:tr h="${emu(0.4)}">${r.map(cell).join("")}</a:tr>`).join("")}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`
  );
};

export interface Slide {
  readonly id: number;
  readonly shapes: string;
  /** Attributes of p:sld: `show="0"`. */
  readonly attrs?: string;
  /** What follows the slide's pieces: a transition, its movements. */
  readonly after?: string;
  /** Pictures by the relationship that names them. */
  readonly media?: Readonly<Record<string, Uint8Array>>;
}

function opened(bytes: Uint8Array): OpenDocument {
  const r = openPackage(bytes, DEFAULT_LIMITS, ["presentation"]);
  if (!r.ok) throw new Error(r.refusal.detail);
  return r.doc;
}
function written(bytes: Uint8Array, edits: readonly PartEdit[]): Uint8Array {
  const r = replaceParts(opened(bytes), edits);
  if (!r.ok) throw new Error(r.refusal.detail);
  return savePackage(r.doc);
}
const name = (s: string): PartName => s as PartName;

/** The text of a deck's part: "/ppt/slides/slide1.xml". */
export function partOf(bytes: Uint8Array, part: string): string {
  const read = partXml(opened(bytes), part);
  return read?.ok === true ? read.xml.text : "";
}
export const partNames = (bytes: Uint8Array): string[] => packageParts(opened(bytes)).map((p) => p.name);
/** The deck with a part's text rewritten, which must change. */
export function rewritten(bytes: Uint8Array, part: string, edit: (xml: string) => string): Uint8Array {
  const [was, now] = [partOf(bytes, part), edit(partOf(bytes, part))];
  if (was === now) throw new Error(`${part} was left as it was`);
  return written(bytes, [{ part: name(part), text: now }]);
}

/** A PNG's bytes, or what stands for them: no test draws one. */
export const image = (seed: number): Uint8Array => Uint8Array.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, ...Array.from({ length: 40 }, (_, k) => (seed * 31 + k) % 256)]);

/** A deck of these slides, each on the layout "Title and Content" and in the part of its place. */
export function deck(slides: readonly Slide[]): Uint8Array {
  const start = pptxStarter();
  const doc = opened(start);
  const layout = packageParts(doc).find((p) => p.name.includes("/slideLayouts/") && p.xml?.text.includes('name="Title and Content"') === true)?.name ?? "";
  const edits: PartEdit[] = slides.flatMap((s, k): PartEdit[] => {
    const media = Object.entries(s.media ?? {});
    const rels = [
      `<Relationship Id="rId1" Type="${REL}/slideLayout" Target="../slideLayouts/${layout.split("/").at(-1)}"/>`,
      ...media.map(([id], m) => `<Relationship Id="${id}" Type="${REL}/image" Target="../media/s${k + 1}i${m + 1}.png"/>`),
    ];
    return [
      {
        part: name(`/ppt/slides/slide${k + 1}.xml`),
        text: `${XML_DECLARATION}<p:sld ${NS}${s.attrs === undefined ? "" : ` ${s.attrs}`}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${s.shapes}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>${s.after ?? ""}</p:sld>`,
      },
      { part: name(`/ppt/slides/_rels/slide${k + 1}.xml.rels`), text: `${XML_DECLARATION}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join("")}</Relationships>` },
      ...media.map(([, bytes], m): PartEdit => ({ part: name(`/ppt/media/s${k + 1}i${m + 1}.png`), bytes })),
    ];
  });
  const types = partOf(start, CONTENT_TYPES_PART);
  const own = slides.slice(1).map((_, k) => `<Override PartName="/ppt/slides/slide${k + 2}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`);
  const png = types.includes('Extension="png"') ? "" : '<Default Extension="png" ContentType="image/png"/>';
  const list = slides.map((s, k) => `<p:sldId id="${s.id}" r:id="${k === 0 ? "rId2" : `rIdS${k + 1}`}"/>`).join("");
  return written(start, [
    ...edits,
    { part: CONTENT_TYPES_PART, text: types.replace(/(<Types[^>]*>)/u, `$1${png}`).replace("</Types>", `${own.join("")}</Types>`) },
    { part: name("/ppt/presentation.xml"), text: partOf(start, "/ppt/presentation.xml").replace(/<p:sldIdLst>.*<\/p:sldIdLst>/u, `<p:sldIdLst>${list}</p:sldIdLst>`) },
    {
      part: name("/ppt/_rels/presentation.xml.rels"),
      text: partOf(start, "/ppt/_rels/presentation.xml.rels").replace(
        "</Relationships>",
        `${slides.slice(1).map((_, k) => `<Relationship Id="rIdS${k + 2}" Type="${REL}/slide" Target="slides/slide${k + 2}.xml"/>`).join("")}</Relationships>`,
      ),
    },
  ]);
}

/** The deck as a program writes it that knows only what is drawn: every shape's id and name anew, its place, size, face and colour spelled out. */
export function anew(bytes: Uint8Array, slides: number): Uint8Array {
  const renamed = (xml: string): string => xml.replace(/<p:cNvPr id="(\d+)" name="[^"]*"/gu, (_, id: string) => `<p:cNvPr id="${Number(id) + 80}" name="PlaceHolder ${id}"`);
  let out = rewritten(bytes, "/ppt/slideMasters/slideMaster1.xml", (xml) => renamed(xml).replace(/<p:clrMap /u, '<p:clrMap  '));
  for (let k = 1; k <= 12; k++) if (partOf(out, `/ppt/slideLayouts/slideLayout${k}.xml`).includes("<p:cNvPr ")) out = rewritten(out, `/ppt/slideLayouts/slideLayout${k}.xml`, (xml) => renamed(xml));
  for (let k = 1; k <= slides; k++)
    out = rewritten(out, `/ppt/slides/slide${k}.xml`, (xml) =>
      renamed(xml)
        .replace(/<a:off x="(\d+)"/gu, (_, x: string) => `<a:off x="${Number(x) - 360}"`)
        .replace(/<a:r><a:t>(\w+) /gu, '<a:r><a:rPr lang="en-GB" spc="-1" strike="noStrike"/><a:t>$1</a:t></a:r><a:r><a:rPr strike="noStrike" u="none"/><a:t> '),
    );
  return out;
}

/** The deck with a slide from another one at its end, which brought its own layout, master and theme, in another typeface. */
export function pasted(bytes: Uint8Array, slide: Slide): Uint8Array {
  const [MASTER, LAYOUT] = ["/ppt/slideMasters/slideMaster1.xml", partNames(bytes).find((p) => p.includes("/slideLayouts/") && partOf(bytes, p).includes('name="Title and Content"')) ?? ""];
  const rels = (...of: readonly (readonly [string, string, string])[]): string =>
    `${XML_DECLARATION}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${of.map(([id, type, target]) => `<Relationship Id="${id}" Type="${REL}/${type}" Target="${target}"/>`).join("")}</Relationships>`;
  const theme = partNames(bytes).find((p) => p.includes("/theme/")) ?? "";
  const pptType = (of: string): string => `application/vnd.openxmlformats-officedocument.presentationml.${of}+xml`;
  const add = (part: string, before: string, xml: string): PartEdit => ({ part: name(part), text: partOf(bytes, part).replace(before, `${xml}${before}`) });
  return written(bytes, [
    { part: name("/ppt/slides/slide99.xml"), text: `${XML_DECLARATION}<p:sld ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${slide.shapes}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>` },
    { part: name("/ppt/slides/_rels/slide99.xml.rels"), text: rels(["rId1", "slideLayout", "../slideLayouts/slideLayout99.xml"]) },
    { part: name("/ppt/slideLayouts/slideLayout99.xml"), text: partOf(bytes, LAYOUT) },
    { part: name("/ppt/slideLayouts/_rels/slideLayout99.xml.rels"), text: rels(["rId1", "slideMaster", "../slideMasters/slideMaster99.xml"]) },
    { part: name("/ppt/slideMasters/slideMaster99.xml"), text: partOf(bytes, MASTER).replace(/<p:sldLayoutIdLst>.*<\/p:sldLayoutIdLst>/su, '<p:sldLayoutIdLst><p:sldLayoutId id="2147489001" r:id="rId1"/></p:sldLayoutIdLst>') },
    { part: name("/ppt/slideMasters/_rels/slideMaster99.xml.rels"), text: rels(["rId1", "slideLayout", "../slideLayouts/slideLayout99.xml"], ["rId2", "theme", "../theme/theme99.xml"]) },
    { part: name("/ppt/theme/theme99.xml"), text: partOf(bytes, theme).replace(/<a:latin typeface="[^"]*"/gu, '<a:latin typeface="Georgia"') },
    add(CONTENT_TYPES_PART, "</Types>", [["slides/slide99", pptType("slide")], ["slideLayouts/slideLayout99", pptType("slideLayout")], ["slideMasters/slideMaster99", pptType("slideMaster")], ["theme/theme99", "application/vnd.openxmlformats-officedocument.theme+xml"]].map(([part, type]) => `<Override PartName="/ppt/${part}.xml" ContentType="${type}"/>`).join("")),
    { part: name("/ppt/presentation.xml"), text: partOf(bytes, "/ppt/presentation.xml").replace("</p:sldMasterIdLst>", '<p:sldMasterId id="2147489000" r:id="rIdM99"/></p:sldMasterIdLst>').replace("</p:sldIdLst>", `<p:sldId id="${slide.id}" r:id="rIdS99"/></p:sldIdLst>`) },
    add("/ppt/_rels/presentation.xml.rels", "</Relationships>", `<Relationship Id="rIdM99" Type="${REL}/slideMaster" Target="slideMasters/slideMaster99.xml"/><Relationship Id="rIdS99" Type="${REL}/slide" Target="slides/slide99.xml"/>`),
  ]);
}

/** The deck with a font packed in it, or what stands for one: no test draws it. */
export function withFont(bytes: Uint8Array, typeface: string): Uint8Array {
  const swap = (part: string, from: string, to: string): PartEdit => ({ part: name(part), text: partOf(bytes, part).replace(from, to) });
  return written(bytes, [
    { part: name("/ppt/fonts/font1.fntdata"), bytes: image(7) },
    swap(CONTENT_TYPES_PART, "<Default ", '<Default Extension="fntdata" ContentType="application/x-fontdata"/><Default '),
    { part: name("/ppt/presentation.xml"), text: partOf(bytes, "/ppt/presentation.xml").replace(/<p:notesSz [^>]*>/u, (size) => `${size}<p:embeddedFontLst><p:embeddedFont><p:font typeface="${typeface}"/><p:regular r:id="rIdF1"/></p:embeddedFont></p:embeddedFontLst>`) },
    swap("/ppt/_rels/presentation.xml.rels", "</Relationships>", `<Relationship Id="rIdF1" Type="${REL}/font" Target="fonts/font1.fntdata"/></Relationships>`),
  ]);
}
