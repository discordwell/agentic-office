// A deck's starter: a 16:9 deck of one master with twelve layouts in one of the starter themes (pptx-themes.ts,
// pptx-master.ts, pptx-layouts.ts), and one title slide whose kicker, title and subtitle placeholders are empty, as a
// slide added from that layout is, written by the core's own writer from code. A new deck's first writes fill the title
// slide and add slides from the layouts, which carry the slide number and the deck's footer; its tables take the
// starter's own table style (table-style.ts). No document properties and no clock: a theme and a footer give the same
// bytes every time.
import { XML_DECLARATION } from "../opc/edits.ts";
import { writeZip } from "../opc/zip-write.ts";
import { wholeData } from "../opc/part-data.ts";
import { encodeUtf8 } from "../xml/codec.ts";
import { layoutsOf, layoutXml } from "./pptx-layouts.ts";
import { masterXml, notesMasterXml, PML_NS, SLIDE_H, SLIDE_W, TREE_HEAD } from "./pptx-master.ts";
import { DEFAULT_THEME, THEMES, type DeckTheme } from "./pptx-themes.ts";
import { TABLE_STYLES } from "./table-style.ts";
import { themeXml } from "./theme.ts";

const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG = "http://schemas.openxmlformats.org/package/2006/relationships";
const PML = "application/vnd.openxmlformats-officedocument.presentationml";
const THEME = "application/vnd.openxmlformats-officedocument.theme+xml";

const rel = (id: string, type: string, target: string): string =>
  `<Relationship Id="${id}" Type="${R}/${type}" Target="${target}"/>`;
const rels = (...items: readonly string[]): string =>
  `<Relationships xmlns="${PKG}">${items.join("")}</Relationships>`;
const override = (part: string, type: string): string =>
  `<Override PartName="/${part}" ContentType="${type}"/>`;
const layoutPart = (i: number): string => `ppt/slideLayouts/slideLayout${i + 1}.xml`;

/** An empty placeholder of the title slide, as a slide added from its layout holds one. */
const empty = (id: number, name: string, ph: string): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>` +
  `<p:nvPr><p:ph ${ph}/></p:nvPr></p:nvSpPr><p:spPr/>` +
  '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US" dirty="0"/></a:p></p:txBody></p:sp>';

const SLIDE =
  `<p:sld ${PML_NS}><p:cSld><p:spTree>${TREE_HEAD}` +
  empty(4, "Kicker 3", 'type="body" sz="quarter" idx="2"') +
  empty(2, "Title 1", 'type="ctrTitle"') +
  empty(3, "Subtitle 2", 'type="subTitle" idx="1"') +
  "</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>";

/**
 * The look of a text box with none of its own, at each of its levels: PowerPoint takes it from here, not from the
 * master's p:otherStyle, and draws a level that names no colour black, whatever the theme's text colour is.
 */
const DEFAULT_TEXT = Array.from(
  { length: 9 },
  (_, i) =>
    `<a:lvl${i + 1}pPr><a:defRPr sz="1800"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill>` +
    `<a:latin typeface="+mn-lt"/></a:defRPr></a:lvl${i + 1}pPr>`,
).join("");

const PRESENTATION =
  `<p:presentation ${PML_NS}>` +
  '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>' +
  '<p:notesMasterIdLst><p:notesMasterId r:id="rId3"/></p:notesMasterIdLst>' +
  '<p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst>' +
  `<p:sldSz cx="${SLIDE_W}" cy="${SLIDE_H}"/><p:notesSz cx="${SLIDE_H}" cy="9144000"/>` +
  `<p:defaultTextStyle>${DEFAULT_TEXT}</p:defaultTextStyle>` +
  "</p:presentation>";

function contentTypes(layouts: number): string {
  return [
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
    '<Default Extension="xml" ContentType="application/xml"/>',
    override("ppt/presentation.xml", `${PML}.presentation.main+xml`),
    override("ppt/presProps.xml", `${PML}.presProps+xml`),
    override("ppt/tableStyles.xml", `${PML}.tableStyles+xml`),
    override("ppt/slideMasters/slideMaster1.xml", `${PML}.slideMaster+xml`),
    ...Array.from({ length: layouts }, (_, i) => override(layoutPart(i), `${PML}.slideLayout+xml`)),
    override("ppt/slides/slide1.xml", `${PML}.slide+xml`),
    override("ppt/notesMasters/notesMaster1.xml", `${PML}.notesMaster+xml`),
    override("ppt/theme/theme1.xml", THEME),
    override("ppt/theme/theme2.xml", THEME),
    "</Types>",
  ].join("");
}

const toMaster = rel("rId1", "slideMaster", "../slideMasters/slideMaster1.xml");

/** The parts in archive order, the content types first. */
function parts(theme: DeckTheme, footer: string | null): readonly (readonly [string, string])[] {
  const t = THEMES[theme];
  const layouts = layoutsOf(t, footer);
  return [
    ["[Content_Types].xml", contentTypes(layouts.length)],
    ["_rels/.rels", rels(rel("rId1", "officeDocument", "ppt/presentation.xml"))],
    ["ppt/presentation.xml", PRESENTATION],
    [
      "ppt/_rels/presentation.xml.rels",
      rels(
        rel("rId1", "slideMaster", "slideMasters/slideMaster1.xml"),
        rel("rId2", "slide", "slides/slide1.xml"),
        rel("rId3", "notesMaster", "notesMasters/notesMaster1.xml"),
        rel("rId4", "theme", "theme/theme1.xml"),
        rel("rId5", "presProps", "presProps.xml"),
        rel("rId6", "tableStyles", "tableStyles.xml"),
      ),
    ],
    ["ppt/presProps.xml", `<p:presentationPr ${PML_NS}/>`],
    ["ppt/tableStyles.xml", TABLE_STYLES],
    ["ppt/slides/slide1.xml", SLIDE],
    [
      "ppt/slides/_rels/slide1.xml.rels",
      rels(rel("rId1", "slideLayout", "../slideLayouts/slideLayout1.xml")),
    ],
    ["ppt/slideMasters/slideMaster1.xml", masterXml(t, layouts.length, footer)],
    [
      "ppt/slideMasters/_rels/slideMaster1.xml.rels",
      rels(
        ...layouts.map((_, i) =>
          rel(`rId${i + 1}`, "slideLayout", `../slideLayouts/slideLayout${i + 1}.xml`),
        ),
        rel(`rId${layouts.length + 1}`, "theme", "../theme/theme1.xml"),
      ),
    ],
    ...layouts.flatMap((l, i): (readonly [string, string])[] => [
      [layoutPart(i), layoutXml(l)],
      [`ppt/slideLayouts/_rels/slideLayout${i + 1}.xml.rels`, rels(toMaster)],
    ]),
    ["ppt/notesMasters/notesMaster1.xml", notesMasterXml()],
    [
      "ppt/notesMasters/_rels/notesMaster1.xml.rels",
      rels(rel("rId1", "theme", "../theme/theme2.xml")),
    ],
    ["ppt/theme/theme1.xml", themeXml(t, t.name)],
    ["ppt/theme/theme2.xml", themeXml(t, `${t.name} notes`)],
  ];
}

/** A new deck: one empty title slide on a master of twelve layouts, 16:9, in a starter theme, with a footer or none. */
export function pptxStarter(
  theme: DeckTheme = DEFAULT_THEME,
  footer: string | null = null,
): Uint8Array {
  const entries = parts(theme, footer).map(([name, xml]) => ({
    kind: "data" as const,
    name,
    data: wholeData(encodeUtf8(`${XML_DECLARATION}${xml}`)),
    like: null,
  }));
  return writeZip(entries, new Uint8Array(0), new Uint8Array(0));
}
