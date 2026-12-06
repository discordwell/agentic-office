// Small decks for core/pml's tests, written part by part: a master with one layout, slides in a chosen p:sldIdLst
// order, and any further presentation.xml children. Strict writes Strict's relationship namespace.
import { strToU8, zipSync } from "fflate";

const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const PKG = "http://schemas.openxmlformats.org/package/2006/relationships";
const NS =
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const P14 = 'xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"';
const CT = "application/vnd.openxmlformats-officedocument.presentationml";
const TREE =
  '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>';

export interface FixtureSlide {
  /** The slide's spTree children. */
  readonly shapes: string;
  readonly id: number;
  /** Its part's number: ppt/slides/slide{part}.xml. */
  readonly part: number;
}
export interface FixtureDeck {
  /** In p:sldIdLst order, which need not be the parts' order. */
  readonly slides: readonly FixtureSlide[];
  /** Further children of p:presentation, after p:sldSz: p:custShowLst, p:extLst. */
  readonly presentationTail?: string;
  readonly strict?: boolean;
}

function rels(items: readonly (readonly [string, string, string])[], strict: boolean): Uint8Array {
  const base = strict
    ? "http://purl.oclc.org/ooxml/officeDocument/relationships"
    : "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const body = items
    .map(
      ([id, type, target]) =>
        `<Relationship Id="${id}" Type="${base}/${type}" Target="${target}"/>`,
    )
    .join("");
  return strToU8(`${DECL}<Relationships xmlns="${PKG}">${body}</Relationships>`);
}

export function deckBytes(spec: FixtureDeck): Uint8Array {
  const strict = spec.strict === true;
  const ids = spec.slides.map((s) => `<p:sldId id="${s.id}" r:id="rIdS${s.part}"/>`).join("");
  const files: Record<string, Uint8Array> = {
    "[Content_Types].xml": strToU8(
      `${DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="${CT}.presentation.main+xml"/><Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="${CT}.slideMaster+xml"/><Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="${CT}.slideLayout+xml"/><Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>${spec.slides.map((s) => `<Override PartName="/ppt/slides/slide${s.part}.xml" ContentType="${CT}.slide+xml"/>`).join("")}</Types>`,
    ),
    "_rels/.rels": rels([["rId1", "officeDocument", "ppt/presentation.xml"]], strict),
    "ppt/presentation.xml": strToU8(
      `${DECL}<p:presentation ${NS} ${P14}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rIdM"/></p:sldMasterIdLst><p:sldIdLst>${ids}</p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/>${spec.presentationTail ?? ""}</p:presentation>`,
    ),
    "ppt/_rels/presentation.xml.rels": rels(
      [
        ["rIdM", "slideMaster", "slideMasters/slideMaster1.xml"],
        ["rIdT", "theme", "theme/theme1.xml"],
        ...spec.slides.map((s) => [`rIdS${s.part}`, "slide", `slides/slide${s.part}.xml`] as const),
      ],
      strict,
    ),
    "ppt/theme/theme1.xml": strToU8(
      `${DECL}<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Fixture"><a:themeElements><a:clrScheme name="F"><a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="1F3864"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2><a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2><a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4><a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme><a:fontScheme name="F"><a:majorFont><a:latin typeface="Georgia"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme></a:themeElements></a:theme>`,
    ),
    "ppt/slideMasters/slideMaster1.xml": strToU8(
      `${DECL}<p:sldMaster ${NS}><p:cSld><p:spTree>${TREE}</p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rIdL"/></p:sldLayoutIdLst></p:sldMaster>`,
    ),
    "ppt/slideMasters/_rels/slideMaster1.xml.rels": rels(
      [
        ["rIdL", "slideLayout", "../slideLayouts/slideLayout1.xml"],
        ["rIdT", "theme", "../theme/theme1.xml"],
      ],
      strict,
    ),
    "ppt/slideLayouts/slideLayout1.xml": strToU8(
      `${DECL}<p:sldLayout ${NS}><p:cSld name="Blank"><p:spTree>${TREE}</p:spTree></p:cSld></p:sldLayout>`,
    ),
    "ppt/slideLayouts/_rels/slideLayout1.xml.rels": rels(
      [["rIdM", "slideMaster", "../slideMasters/slideMaster1.xml"]],
      strict,
    ),
  };
  for (const s of spec.slides) {
    files[`ppt/slides/slide${s.part}.xml`] = strToU8(
      `${DECL}<p:sld ${NS}><p:cSld><p:spTree>${TREE}${s.shapes}</p:spTree></p:cSld></p:sld>`,
    );
    files[`ppt/slides/_rels/slide${s.part}.xml.rels`] = rels(
      [["rIdL", "slideLayout", "../slideLayouts/slideLayout1.xml"]],
      strict,
    );
  }
  return zipSync(files, { level: 0 });
}

/** A text box with one run of these words. */
export function textBox(id: number, words: string): string {
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="TextBox ${id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="2743200" cy="457200"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${words}</a:t></a:r></a:p></p:txBody></p:sp>`;
}
