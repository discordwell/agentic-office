// The generated deck's theme, master and layouts (ECMA-376 Part 1). One master: titles in the heading font at 36 pt
// in tx2, bodies in the body font with five bullet levels; six layouts, each with the date, footer and slide-number
// placeholders PowerPoint gives a layout. The Section Header layout's title declares its own size, so its slides form
// a class of their own.
import { escAttr, escText } from "../../reference/xml.ts";
import { box, type GBox, type GTheme, type LayoutName } from "./model.ts";

export const NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main";
export const NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
export const NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main";
export const NS3: string = `xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:p="${NS_P}"`;
export const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';

export const SLOTS = [
  "dk1",
  "lt1",
  "dk2",
  "lt2",
  "accent1",
  "accent2",
  "accent3",
  "accent4",
  "accent5",
  "accent6",
  "hlink",
  "folHlink",
] as const;

export const off = (b: GBox): string =>
  `<a:xfrm><a:off x="${b.x}" y="${b.y}"/><a:ext cx="${b.w}" cy="${b.h}"/></a:xfrm>`;

function fill(slot: string, mods = ""): string {
  return `<a:solidFill><a:schemeClr val="${slot}">${mods}</a:schemeClr></a:solidFill>`;
}

export function themeXml(t: GTheme): string {
  const colors = SLOTS.map((s) => {
    const rgb = t.colors[s] ?? "000000";
    return s === "dk1" || s === "lt1"
      ? `<a:${s}><a:sysClr val="${s === "dk1" ? "windowText" : "window"}" lastClr="${rgb}"/></a:${s}>`
      : `<a:${s}><a:srgbClr val="${rgb}"/></a:${s}>`;
  }).join("");
  const font = (face: string): string =>
    `<a:latin typeface="${escAttr(face)}"/><a:ea typeface=""/><a:cs typeface=""/>`;
  const ph = '<a:schemeClr val="phClr"/>';
  const solid = `<a:solidFill>${ph}</a:solidFill>`;
  const line = (w: number): string =>
    `<a:ln w="${w}" cap="flat" cmpd="sng" algn="ctr">${solid}<a:prstDash val="solid"/><a:miter lim="800000"/></a:ln>`;
  return (
    `${DECL}<a:theme xmlns:a="${NS_A}" name="${escAttr(t.name)}"><a:themeElements>` +
    `<a:clrScheme name="${escAttr(t.name)}">${colors}</a:clrScheme>` +
    `<a:fontScheme name="${escAttr(t.name)}"><a:majorFont>${font(t.major)}</a:majorFont>` +
    `<a:minorFont>${font(t.minor)}</a:minorFont></a:fontScheme>` +
    `<a:fmtScheme name="${escAttr(t.name)}"><a:fillStyleLst>${solid}${solid}${solid}</a:fillStyleLst>` +
    `<a:lnStyleLst>${line(6350)}${line(12700)}${line(19050)}</a:lnStyleLst>` +
    "<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle>" +
    "<a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>" +
    `<a:bgFillStyleLst>${solid}${solid}${solid}</a:bgFillStyleLst></a:fmtScheme>` +
    "</a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>"
  );
}

/** The five body levels: size in points, bullet, left margin and hanging indent in EMU. */
const LEVELS: readonly (readonly [size: number, char: string, marL: number])[] = [
  [24, "•", 228_600],
  [20, "◦", 685_800],
  [18, "▪", 1_143_000],
  [16, "–", 1_600_200],
  [16, "»", 2_057_400],
];

function bodyLevels(): string {
  return LEVELS.map(
    ([size, char, marL], i) =>
      `<a:lvl${i + 1}pPr marL="${marL}" indent="-228600" algn="l"><a:spcBef><a:spcPts val="1000"/></a:spcBef>` +
      `<a:buFont typeface="Arial"/><a:buChar char="${char}"/>` +
      `<a:defRPr sz="${size * 100}">${fill("tx1")}<a:latin typeface="+mn-lt"/></a:defRPr></a:lvl${i + 1}pPr>`,
  ).join("");
}

function txStyles(): string {
  const title =
    '<a:lvl1pPr algn="l"><a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:buNone/>' +
    `<a:defRPr sz="3600">${fill("tx2")}<a:latin typeface="+mj-lt"/></a:defRPr></a:lvl1pPr>`;
  const other = `<a:lvl1pPr algn="l"><a:defRPr sz="1800">${fill("tx1")}<a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr>`;
  return `<p:txStyles><p:titleStyle>${title}</p:titleStyle><p:bodyStyle>${bodyLevels()}</p:bodyStyle><p:otherStyle>${other}</p:otherStyle></p:txStyles>`;
}

export const TITLE_BOX: GBox = box(0.92, 0.4, 11.5, 1.45);
export const BODY_BOX: GBox = box(0.92, 2.0, 11.5, 4.76);
const FOOT_Y = 6.95;

interface PhSpec {
  readonly id: number;
  readonly name: string;
  /** The p:ph element's attributes, as written. */
  readonly ph: string;
  readonly box?: GBox;
  readonly lstStyle?: string;
  readonly bodyPr?: string;
  readonly text?: string;
  /** The paragraph holds a slide-number field, as a master's number placeholder does. */
  readonly slideNumber?: boolean;
}

const NUMBER_FIELD =
  '<a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum"><a:rPr lang="en-US"/><a:t>‹#›</a:t></a:fld>';

export function phXml(p: PhSpec): string {
  const xfrm = p.box === undefined ? "" : off(p.box);
  const text = p.text ?? "";
  return (
    `<p:sp><p:nvSpPr><p:cNvPr id="${p.id}" name="${escAttr(p.name)}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>` +
    `<p:nvPr><p:ph ${p.ph}/></p:nvPr></p:nvSpPr><p:spPr>${xfrm}</p:spPr>` +
    `<p:txBody><a:bodyPr${p.bodyPr ?? ""}/><a:lstStyle>${p.lstStyle ?? ""}</a:lstStyle>` +
    `<a:p>${p.slideNumber === true ? NUMBER_FIELD : text === "" ? "" : `<a:r><a:rPr lang="en-US"/><a:t>${escText(text)}</a:t></a:r>`}<a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>`
  );
}

/** The date, footer and slide-number placeholders. On the master with `styled`, as PowerPoint writes them: the date and
 * the footer at 12 pt too, the footer centred, and the number a slide-number field. */
const footers = (first: number, master: boolean, styled = false): string =>
  [
    phXml({
      id: first,
      name: "Date Placeholder",
      ph: `type="dt" sz="half" idx="${master ? 2 : 10}"`,
      ...(master ? { box: box(0.92, FOOT_Y, 3.0, 0.4) } : {}),
      ...(master && styled
        ? { lstStyle: '<a:lvl1pPr algn="l"><a:defRPr sz="1200"/></a:lvl1pPr>' }
        : {}),
    }),
    phXml({
      id: first + 1,
      name: "Footer Placeholder",
      ph: `type="ftr" sz="quarter" idx="${master ? 3 : 11}"`,
      ...(master ? { box: box(4.42, FOOT_Y, 4.5, 0.4) } : {}),
      ...(master && styled
        ? { lstStyle: '<a:lvl1pPr algn="ctr"><a:defRPr sz="1200"/></a:lvl1pPr>' }
        : {}),
    }),
    phXml({
      id: first + 2,
      name: "Slide Number Placeholder",
      ph: `type="sldNum" sz="quarter" idx="${master ? 4 : 12}"`,
      ...(master
        ? {
            box: box(9.42, FOOT_Y, 3.0, 0.4),
            lstStyle: '<a:lvl1pPr algn="r"><a:defRPr sz="1200"/></a:lvl1pPr>',
            slideNumber: styled,
          }
        : {}),
    }),
  ].join("");

const tree = (inner: string): string =>
  '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
  '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>' +
  `${inner}</p:spTree>`;

export const CLR_MAP =
  'bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"';

/** The master, with its layouts as r:ids rId1 to rIdN in LAYOUTS order and its theme as rId(N+1). */
export function masterXml(footerStyles = false): string {
  const shapes =
    phXml({
      id: 2,
      name: "Title Placeholder 1",
      ph: 'type="title"',
      box: TITLE_BOX,
      bodyPr: ' anchor="ctr"',
    }) +
    phXml({ id: 3, name: "Text Placeholder 2", ph: 'type="body" idx="1"', box: BODY_BOX }) +
    footers(4, true, footerStyles);
  const ids = LAYOUTS.map(
    (_, i) => `<p:sldLayoutId id="${2_147_483_649 + i}" r:id="rId${i + 1}"/>`,
  ).join("");
  return (
    `${DECL}<p:sldMaster ${NS3}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>` +
    `${tree(shapes)}</p:cSld><p:clrMap ${CLR_MAP}/><p:sldLayoutIdLst>${ids}</p:sldLayoutIdLst>${txStyles()}</p:sldMaster>`
  );
}

const lvl1 = (inner: string, attrs = ""): string => `<a:lvl1pPr${attrs}>${inner}</a:lvl1pPr>`;

/** Each layout's placeholders after its own title; the footers follow. */
function layoutShapes(name: LayoutName, sectionTitle: number): string {
  const title = (b?: GBox, lst?: string, bodyPr?: string): string =>
    phXml({
      id: 2,
      name: "Title 1",
      ph: 'type="title"',
      ...(b ? { box: b } : {}),
      ...(lst ? { lstStyle: lst } : {}),
      ...(bodyPr ? { bodyPr } : {}),
    });
  switch (name) {
    case "Title Slide":
      return (
        phXml({
          id: 2,
          name: "Title 1",
          ph: 'type="ctrTitle"',
          box: box(1.67, 2.15, 10.0, 1.6),
          bodyPr: ' anchor="b"',
          lstStyle: lvl1('<a:defRPr sz="4400"/>', ' algn="ctr"'),
        }) +
        phXml({
          id: 3,
          name: "Subtitle 2",
          ph: 'type="subTitle" idx="1"',
          box: box(1.67, 3.9, 10.0, 1.1),
          lstStyle: lvl1(
            `<a:buNone/><a:defRPr sz="2000">${fill("accent1")}</a:defRPr>`,
            ' marL="0" indent="0" algn="ctr"',
          ),
        })
      );
    case "Title and Content":
      return title() + phXml({ id: 3, name: "Content Placeholder 2", ph: 'idx="1"' });
    case "Section Header":
      return (
        title(
          box(0.92, 1.71, 11.5, 2.85),
          lvl1(`<a:defRPr sz="${sectionTitle * 100}"/>`),
          ' anchor="b"',
        ) +
        phXml({
          id: 3,
          name: "Text Placeholder 2",
          ph: 'type="body" idx="1"',
          box: box(0.92, 4.59, 11.5, 1.5),
          lstStyle: lvl1('<a:buNone/><a:defRPr sz="2000"/>', ' marL="0" indent="0"'),
        })
      );
    case "Two Content":
      return (
        title() +
        phXml({
          id: 3,
          name: "Content Placeholder 2",
          ph: 'sz="half" idx="1"',
          box: box(0.92, 2.0, 5.67, 4.76),
        }) +
        phXml({
          id: 4,
          name: "Content Placeholder 3",
          ph: 'sz="half" idx="2"',
          box: box(6.75, 2.0, 5.67, 4.76),
        })
      );
    case "Title Only":
      return title();
    case "Blank":
      return "";
  }
}

export const LAYOUTS: readonly { readonly name: LayoutName; readonly type: string }[] = [
  { name: "Title Slide", type: "title" },
  { name: "Title and Content", type: "obj" },
  { name: "Section Header", type: "secHead" },
  { name: "Two Content", type: "twoObj" },
  { name: "Title Only", type: "titleOnly" },
  { name: "Blank", type: "blank" },
];

export function layoutXml(name: LayoutName, sectionTitle: number): string {
  const type = LAYOUTS.find((l) => l.name === name)?.type ?? "obj";
  const shapes = layoutShapes(name, sectionTitle);
  const first = name === "Blank" ? 2 : (shapes.match(/<p:sp>/g)?.length ?? 0) + 2;
  return (
    `${DECL}<p:sldLayout ${NS3} type="${type}" preserve="1"><p:cSld name="${escAttr(name)}">` +
    `${tree(shapes + footers(first, false))}</p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`
  );
}

/** A layout placeholder's place, for a slide placeholder with no box of its own. */
export function layoutBox(
  name: LayoutName,
  ph: { readonly type: string; readonly idx: number },
): GBox {
  if (name === "Title Slide")
    return ph.idx === 0 ? box(1.67, 2.15, 10.0, 1.6) : box(1.67, 3.9, 10.0, 1.1);
  if (name === "Section Header")
    return ph.idx === 0 ? box(0.92, 1.71, 11.5, 2.85) : box(0.92, 4.59, 11.5, 1.5);
  if (name === "Two Content" && ph.idx > 0)
    return ph.idx === 1 ? box(0.92, 2.0, 5.67, 4.76) : box(6.75, 2.0, 5.67, 4.76);
  return ph.type === "title" ? TITLE_BOX : BODY_BOX;
}
