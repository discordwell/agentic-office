// The deck-wide parts: presentation.xml with its slide, master and notes-master lists, custom shows, default text
// style and sections (p14:sectionLst, ECMA-376 Part 1); docProps with TitlesOfParts in PowerPoint's order (fonts,
// theme, slide titles); the property parts and the table style that the tables name; and [Content_Types].xml.
import { escAttr, escText } from "../../reference/xml.ts";
import { DECL, NS3 } from "./masters.ts";
import { SLIDE, type GDeck } from "./model.ts";
import { TABLE_STYLE } from "./shapes.ts";

const P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main";
const SECTIONS_URI = "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}";
export const FIRST_SLIDE_ID = 256;

/** A fixed GUID per index, so a seed gives the same bytes. */
export const guid = (n: number): string =>
  `{${(0x5ec70000 + n).toString(16).toUpperCase().padStart(8, "0")}-0000-4000-8000-000000000000}`;

function defaultTextStyle(): string {
  const levels = Array.from(
    { length: 9 },
    (_, i) =>
      `<a:lvl${i + 1}pPr marL="${i * 457_200}" algn="l"><a:defRPr sz="1800">` +
      '<a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr>' +
      `</a:lvl${i + 1}pPr>`,
  ).join("");
  return `<p:defaultTextStyle>${levels}</p:defaultTextStyle>`;
}

/** Relationship ids of presentation.xml: rId1 the master, then one per slide, then the notes master. */
export const slideRid = (i: number): string => `rId${i + 2}`;

export function presentationXml(deck: GDeck, notesMasterRid: string): string {
  const ids = deck.slides
    .map((_, i) => `<p:sldId id="${FIRST_SLIDE_ID + i}" r:id="${slideRid(i)}"/>`)
    .join("");
  const shows = (deck.customShows ?? [])
    .map(
      (s, n) =>
        `<p:custShow name="${escAttr(s.name)}" id="${n}"><p:sldLst>${s.slides.map((i) => `<p:sld r:id="${slideRid(i)}"/>`).join("")}</p:sldLst></p:custShow>`,
    )
    .join("");
  const sections = (deck.sections ?? [])
    .map(
      (s, n) =>
        `<p14:section name="${escAttr(s.name)}" id="${guid(n)}"><p14:sldIdLst>` +
        s.slides.map((i) => `<p14:sldId id="${FIRST_SLIDE_ID + i}"/>`).join("") +
        "</p14:sldIdLst></p14:section>",
    )
    .join("");
  return (
    `${DECL}<p:presentation ${NS3} saveSubsetFonts="1">` +
    '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>' +
    `<p:notesMasterIdLst><p:notesMasterId r:id="${notesMasterRid}"/></p:notesMasterIdLst>` +
    `<p:sldIdLst>${ids}</p:sldIdLst><p:sldSz cx="${SLIDE.cx}" cy="${SLIDE.cy}"/><p:notesSz cx="6858000" cy="9144000"/>` +
    (shows === "" ? "" : `<p:custShowLst>${shows}</p:custShowLst>`) +
    defaultTextStyle() +
    (sections === ""
      ? ""
      : `<p:extLst><p:ext uri="${SECTIONS_URI}"><p14:sectionLst xmlns:p14="${P14}">${sections}</p14:sectionLst></p:ext></p:extLst>`) +
    "</p:presentation>"
  );
}

/** A slide's title as PowerPoint lists it in TitlesOfParts: its title or centred title placeholder's text. */
export function slideTitle(deck: GDeck, i: number): string {
  const p = deck.slides[i]?.pieces.find(
    (x) => x.kind === "shape" && (x.ph?.type === "title" || x.ph?.type === "ctrTitle"),
  );
  if (p?.kind !== "shape") return "";
  return (p.body?.paras ?? []).map((q) => q.runs.map((r) => r.text).join("")).join(" ");
}

export function appXml(deck: GDeck, notes: number, paragraphs: number, words: number): string {
  const fonts = [...new Set(["Arial", deck.theme.major, deck.theme.minor])];
  const titles = deck.slides.map((_, i) => slideTitle(deck, i));
  const parts = [...fonts, deck.theme.name, ...titles];
  const vt = (s: string): string => `<vt:lpstr>${escText(s)}</vt:lpstr>`;
  const pair = (name: string, n: number): string =>
    `<vt:variant><vt:lpstr>${name}</vt:lpstr></vt:variant><vt:variant><vt:i4>${n}</vt:i4></vt:variant>`;
  return (
    `${DECL}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" ` +
    'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">' +
    `<TotalTime>0</TotalTime><Words>${words}</Words><Application>ao deck generator</Application>` +
    `<PresentationFormat>Widescreen</PresentationFormat><Paragraphs>${paragraphs}</Paragraphs>` +
    `<Slides>${deck.slides.length}</Slides><Notes>${notes}</Notes>` +
    `<HiddenSlides>${deck.slides.filter((s) => s.hidden === true).length}</HiddenSlides><MMClips>0</MMClips>` +
    '<ScaleCrop>false</ScaleCrop><HeadingPairs><vt:vector size="6" baseType="variant">' +
    `${pair("Fonts Used", fonts.length)}${pair("Theme", 1)}${pair("Slide Titles", titles.length)}</vt:vector></HeadingPairs>` +
    `<TitlesOfParts><vt:vector size="${parts.length}" baseType="lpstr">${parts.map(vt).join("")}</vt:vector></TitlesOfParts>` +
    "<LinksUpToDate>false</LinksUpToDate><SharedDoc>false</SharedDoc><HyperlinksChanged>false</HyperlinksChanged>" +
    "<AppVersion>16.0000</AppVersion></Properties>"
  );
}

export function coreXml(title: string): string {
  return (
    `${DECL}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ` +
    'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" ' +
    'xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
    `<dc:title>${escText(title)}</dc:title><dc:creator>ao deck generator</dc:creator>` +
    "<cp:lastModifiedBy>ao deck generator</cp:lastModifiedBy><cp:revision>1</cp:revision>" +
    '<dcterms:created xsi:type="dcterms:W3CDTF">2026-01-15T09:00:00Z</dcterms:created>' +
    '<dcterms:modified xsi:type="dcterms:W3CDTF">2026-01-15T09:00:00Z</dcterms:modified></cp:coreProperties>'
  );
}

export const PRES_PROPS: string = `${DECL}<p:presentationPr ${NS3}/>`;
export const VIEW_PROPS: string =
  `${DECL}<p:viewPr ${NS3}><p:normalViewPr><p:restoredLeft sz="15620"/><p:restoredTop sz="94660"/></p:normalViewPr>` +
  '<p:gridSpacing cx="76200" cy="76200"/></p:viewPr>';

/** The one table style the generated tables name, so their text's look is computed. */
export const TABLE_STYLES: string =
  `${DECL}<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="${TABLE_STYLE}">` +
  `<a:tblStyle styleId="${TABLE_STYLE}" styleName="Medium Style 2 - Accent 1">` +
  '<a:wholeTbl><a:tcTxStyle><a:fontRef idx="minor"><a:prstClr val="black"/></a:fontRef><a:schemeClr val="dk1"/></a:tcTxStyle>' +
  '<a:tcStyle><a:tcBdr/><a:fill><a:solidFill><a:schemeClr val="accent1"><a:tint val="20000"/></a:schemeClr></a:solidFill></a:fill></a:tcStyle></a:wholeTbl>' +
  '<a:firstRow><a:tcTxStyle b="on"><a:fontRef idx="minor"><a:prstClr val="black"/></a:fontRef><a:schemeClr val="lt1"/></a:tcTxStyle>' +
  '<a:tcStyle><a:tcBdr/><a:fill><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></a:fill></a:tcStyle></a:firstRow>' +
  "</a:tblStyle></a:tblStyleLst>";

const CT = "application/vnd.openxmlformats-officedocument";
const OVERRIDE: readonly (readonly [RegExp, string])[] = [
  [/^ppt\/presentation\.xml$/, `${CT}.presentationml.presentation.main+xml`],
  [/^ppt\/slideMasters\//, `${CT}.presentationml.slideMaster+xml`],
  [/^ppt\/slideLayouts\//, `${CT}.presentationml.slideLayout+xml`],
  [/^ppt\/slides\//, `${CT}.presentationml.slide+xml`],
  [/^ppt\/notesMasters\//, `${CT}.presentationml.notesMaster+xml`],
  [/^ppt\/notesSlides\//, `${CT}.presentationml.notesSlide+xml`],
  [/^ppt\/theme\//, `${CT}.theme+xml`],
  [/^ppt\/presProps\.xml$/, `${CT}.presentationml.presProps+xml`],
  [/^ppt\/viewProps\.xml$/, `${CT}.presentationml.viewProps+xml`],
  [/^ppt\/tableStyles\.xml$/, `${CT}.presentationml.tableStyles+xml`],
  [/^ppt\/charts\/chart\d+\.xml$/, `${CT}.drawingml.chart+xml`],
  [/^docProps\/core\.xml$/, "application/vnd.openxmlformats-package.core-properties+xml"],
  [/^docProps\/app\.xml$/, `${CT}.extended-properties+xml`],
];

export function contentTypesXml(names: readonly string[]): string {
  const overrides = names.flatMap((n) => {
    if (!n.endsWith(".xml") || n.includes("_rels/")) return [];
    const type = OVERRIDE.find(([re]) => re.test(n))?.[1];
    return type === undefined ? [] : [`<Override PartName="/${n}" ContentType="${type}"/>`];
  });
  return (
    `${DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
    '<Default Extension="png" ContentType="image/png"/>' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    `<Default Extension="xlsx" ContentType="${CT}.spreadsheetml.sheet"/>` +
    `${overrides.join("")}</Types>`
  );
}
