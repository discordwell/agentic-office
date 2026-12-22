// A slide's pieces as PresentationML (ECMA-376 Part 1, 19.3.1: sp, pic, graphicFrame, grpSp, cxnSp) and their text
// bodies as DrawingML. A placeholder with no box of its own writes no a:xfrm, so it takes its layout's place; every
// other piece states its box. Relationships come from the slide's context, numbered as they are asked.
import { escAttr, escText } from "../../reference/xml.ts";
import type { GBody, GColor, GPara, GPh, GPiece, GRun } from "./model.ts";
import { off } from "./masters.ts";

export const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
export const TABLE_STYLE = "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}";

export interface SlideContext {
  /** Each piece's p:cNvPr id by name. */
  readonly ids: ReadonlyMap<string, number>;
  /** A relationship of the slide part; its r:id. */
  rel(type: string, target: string, external?: boolean): string;
  readonly slideTarget: (index: number) => string;
  readonly mediaTarget: (index: number) => string;
  readonly chartTarget: (index: number) => string;
}

export const colorXml = (c: GColor): string =>
  "slot" in c
    ? `<a:solidFill><a:schemeClr val="${c.slot}"/></a:solidFill>`
    : `<a:solidFill><a:srgbClr val="${c.rgb}"/></a:solidFill>`;

function linkXml(r: GRun, ctx: SlideContext): string {
  const l = r.link;
  if (l === undefined) return "";
  if ("url" in l) return `<a:hlinkClick r:id="${ctx.rel(`${REL}/hyperlink`, l.url, true)}"/>`;
  const id = ctx.rel(`${REL}/slide`, ctx.slideTarget(l.slide));
  return `<a:hlinkClick r:id="${id}" action="ppaction://hlinksldjump"/>`;
}

function rPr(r: GRun, ctx: SlideContext): string {
  const attrs =
    (r.size === undefined ? "" : ` sz="${Math.round(r.size * 100)}"`) +
    (r.bold === undefined ? "" : ` b="${r.bold ? 1 : 0}"`) +
    (r.italic === undefined ? "" : ` i="${r.italic ? 1 : 0}"`);
  const inner =
    (r.color === undefined ? "" : colorXml(r.color)) +
    (r.font === undefined ? "" : `<a:latin typeface="${escAttr(r.font)}"/>`) +
    linkXml(r, ctx);
  return inner === ""
    ? `<a:rPr lang="en-US"${attrs} dirty="0"/>`
    : `<a:rPr lang="en-US"${attrs} dirty="0">${inner}</a:rPr>`;
}

function runXml(r: GRun, ctx: SlideContext): string {
  if (r.field === "slidenum") {
    return `<a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum">${rPr(r, ctx)}<a:t>${escText(r.text)}</a:t></a:fld>`;
  }
  return `<a:r>${rPr(r, ctx)}<a:t>${escText(r.text)}</a:t></a:r>`;
}

function paraXml(p: GPara, ctx: SlideContext): string {
  const attrs =
    (p.level === undefined || p.level === 1 ? "" : ` lvl="${p.level - 1}"`) +
    (p.align === undefined ? "" : ` algn="${p.align}"`);
  const bullet =
    p.bullet === undefined
      ? ""
      : p.bullet === "none"
        ? "<a:buNone/>"
        : `<a:buFont typeface="Arial"/><a:buChar char="${escAttr(p.bullet.char)}"/>`;
  const pPr =
    attrs === "" && bullet === ""
      ? ""
      : bullet === ""
        ? `<a:pPr${attrs}/>`
        : `<a:pPr${attrs}>${bullet}</a:pPr>`;
  const size = p.runs[0]?.size;
  const end = `<a:endParaRPr lang="en-US"${size === undefined ? "" : ` sz="${Math.round(size * 100)}"`} dirty="0"/>`;
  return `<a:p>${pPr}${p.runs.map((r) => runXml(r, ctx)).join("")}${end}</a:p>`;
}

export function bodyXml(b: GBody | undefined, ctx: SlideContext, free: boolean): string {
  const attrs =
    (free
      ? ` wrap="${b?.wrap ?? "square"}" rtlCol="0"`
      : b?.wrap === "none"
        ? ' wrap="none"'
        : "") + (b?.anchor === undefined ? "" : ` anchor="${b.anchor}"`);
  const fit =
    b?.autofit === "none"
      ? "<a:noAutofit/>"
      : b?.autofit === "grow"
        ? "<a:spAutoFit/>"
        : b?.autofit === "shrink"
          ? b.fontScale === undefined || b.fontScale === 100
            ? "<a:normAutofit/>"
            : `<a:normAutofit fontScale="${Math.round(b.fontScale * 1000)}"/>`
          : "";
  const bodyPr = fit === "" ? `<a:bodyPr${attrs}/>` : `<a:bodyPr${attrs}>${fit}</a:bodyPr>`;
  const paras = (b?.paras ?? []).map((p) => paraXml(p, ctx)).join("");
  return `<p:txBody>${bodyPr}<a:lstStyle/>${paras === "" ? '<a:p><a:endParaRPr lang="en-US" dirty="0"/></a:p>' : paras}</p:txBody>`;
}

const phAttrs = (ph: GPh): string =>
  ph.type === "obj"
    ? `idx="${ph.idx}"`
    : ph.idx === 0
      ? `type="${ph.type}"`
      : `type="${ph.type}" idx="${ph.idx}"`;
const nvPr = (ph: GPh | undefined): string =>
  ph === undefined ? "<p:nvPr/>" : `<p:nvPr><p:ph ${phAttrs(ph)}/></p:nvPr>`;

function cNvPr(p: GPiece, ctx: SlideContext): string {
  const id = ctx.ids.get(p.name) ?? 0;
  const alt = p.alt === undefined ? "" : ` descr="${escAttr(p.alt)}"`;
  return `<p:cNvPr id="${id}" name="${escAttr(p.name)}"${alt}${p.hidden === true ? ' hidden="1"' : ""}/>`;
}

const geom = (prst: string): string => `<a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>`;

function shapeXml(p: Extract<GPiece, { kind: "shape" }>, ctx: SlideContext): string {
  if (p.ph !== undefined) {
    const xfrm = p.box === undefined ? "" : off(p.box);
    return (
      `<p:sp><p:nvSpPr>${cNvPr(p, ctx)}<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>${nvPr(p.ph)}</p:nvSpPr>` +
      `<p:spPr>${xfrm}</p:spPr>${bodyXml(p.body, ctx, false)}</p:sp>`
    );
  }
  const flag = p.textBox === true ? ' txBox="1"' : "";
  const fill = p.fill === undefined ? (p.textBox === true ? "<a:noFill/>" : "") : colorXml(p.fill);
  const line = p.line === undefined ? "" : `<a:ln w="12700">${colorXml(p.line)}</a:ln>`;
  const xfrm = off(p.box ?? { x: 0, y: 0, w: 0, h: 0 });
  return (
    `<p:sp><p:nvSpPr>${cNvPr(p, ctx)}<p:cNvSpPr${flag}/><p:nvPr/></p:nvSpPr>` +
    `<p:spPr>${xfrm}${geom(p.geom ?? "rect")}${fill}${line}</p:spPr>` +
    `${p.body === undefined && p.textBox !== true ? "" : bodyXml(p.body, ctx, true)}</p:sp>`
  );
}

function tableXml(p: Extract<GPiece, { kind: "table" }>): string {
  const cols = Math.max(1, ...p.rows.map((r) => r.length));
  const w = Math.floor(p.box.w / cols);
  const h = Math.floor(p.box.h / Math.max(1, p.rows.length));
  const grid = Array.from({ length: cols }, () => `<a:gridCol w="${w}"/>`).join("");
  const rows = p.rows
    .map((r) => {
      const cells = Array.from({ length: cols }, (_, i) => {
        const t = r[i] ?? "";
        const run =
          t === "" ? "" : `<a:r><a:rPr lang="en-US" dirty="0"/><a:t>${escText(t)}</a:t></a:r>`;
        return `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p>${run}<a:endParaRPr lang="en-US" dirty="0"/></a:p></a:txBody><a:tcPr/></a:tc>`;
      }).join("");
      return `<a:tr h="${h}">${cells}</a:tr>`;
    })
    .join("");
  return (
    `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl>` +
    `<a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>${TABLE_STYLE}</a:tableStyleId></a:tblPr>` +
    `<a:tblGrid>${grid}</a:tblGrid>${rows}</a:tbl></a:graphicData></a:graphic>`
  );
}

function frameXml(p: Extract<GPiece, { kind: "table" | "chart" }>, ctx: SlideContext): string {
  const graphic =
    p.kind === "table"
      ? tableXml(p)
      : `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">` +
        `<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="${ctx.rel(`${REL}/chart`, ctx.chartTarget(p.chart))}"/>` +
        "</a:graphicData></a:graphic>";
  const xfrm = off(p.box).replace("<a:xfrm>", "<p:xfrm>").replace("</a:xfrm>", "</p:xfrm>");
  return (
    `<p:graphicFrame><p:nvGraphicFramePr>${cNvPr(p, ctx)}<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr>` +
    `${nvPr(p.ph)}</p:nvGraphicFramePr>${xfrm}${graphic}</p:graphicFrame>`
  );
}

function pictureXml(p: Extract<GPiece, { kind: "picture" }>, ctx: SlideContext): string {
  const id = ctx.rel(`${REL}/image`, ctx.mediaTarget(p.media));
  return (
    `<p:pic><p:nvPicPr>${cNvPr(p, ctx)}<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>${nvPr(p.ph)}</p:nvPicPr>` +
    `<p:blipFill><a:blip r:embed="${id}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
    `<p:spPr>${off(p.box)}${geom("rect")}</p:spPr></p:pic>`
  );
}

function groupXml(p: Extract<GPiece, { kind: "group" }>, ctx: SlideContext): string {
  const c = p.child ?? p.box;
  const attrs =
    (p.rot === undefined ? "" : ` rot="${Math.round(p.rot * 60_000)}"`) +
    (p.flipH === true ? ' flipH="1"' : "") +
    (p.flipV === true ? ' flipV="1"' : "");
  const xfrm =
    `<a:xfrm${attrs}><a:off x="${p.box.x}" y="${p.box.y}"/><a:ext cx="${p.box.w}" cy="${p.box.h}"/>` +
    `<a:chOff x="${c.x}" y="${c.y}"/><a:chExt cx="${c.w}" cy="${c.h}"/></a:xfrm>`;
  return (
    `<p:grpSp><p:nvGrpSpPr>${cNvPr(p, ctx)}<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>${xfrm}</p:grpSpPr>` +
    `${p.children.map((m) => pieceXml(m, ctx)).join("")}</p:grpSp>`
  );
}

const ARROW_LINE =
  '<a:ln w="19050"><a:solidFill><a:schemeClr val="accent1"/></a:solidFill><a:tailEnd type="triangle"/></a:ln>';

function connectorXml(p: Extract<GPiece, { kind: "connector" }>, ctx: SlideContext): string {
  const glue = (tag: string, name: string | undefined, idx: number): string =>
    name === undefined ? "" : `<a:${tag} id="${ctx.ids.get(name) ?? 0}" idx="${idx}"/>`;
  const [start, end] = p.sites ?? [3, 1];
  const glued = `${glue("stCxn", p.from, start)}${glue("endCxn", p.to, end)}`;
  const nv = glued === "" ? "<p:cNvCxnSpPr/>" : `<p:cNvCxnSpPr>${glued}</p:cNvCxnSpPr>`;
  const turn =
    (p.rot === undefined || p.rot === 0 ? "" : ` rot="${p.rot * 60_000}"`) +
    (p.flipH === true ? ' flipH="1"' : "") +
    (p.flipV === true ? ' flipV="1"' : "");
  const xfrm = off(p.box).replace("<a:xfrm>", `<a:xfrm${turn}>`);
  const guides = (p.adjusts ?? []).map((v, i) => `<a:gd name="adj${i + 1}" fmla="val ${v}"/>`).join("");
  const preset = geom(p.geom ?? "straightConnector1");
  return (
    `<p:cxnSp><p:nvCxnSpPr>${cNvPr(p, ctx)}${nv}<p:nvPr/></p:nvCxnSpPr>` +
    `<p:spPr>${xfrm}${guides === "" ? preset : preset.replace("<a:avLst/>", `<a:avLst>${guides}</a:avLst>`)}` +
    `${p.look ?? ARROW_LINE}</p:spPr></p:cxnSp>`
  );
}

export function pieceXml(p: GPiece, ctx: SlideContext): string {
  switch (p.kind) {
    case "shape":
      return shapeXml(p, ctx);
    case "picture":
      return pictureXml(p, ctx);
    case "table":
    case "chart":
      return frameXml(p, ctx);
    case "group":
      return groupXml(p, ctx);
    case "connector":
      return connectorXml(p, ctx);
  }
}

/** Every piece's id by name, depth first from 2, as PowerPoint numbers a new slide's shapes. */
export function pieceIds(pieces: readonly GPiece[]): Map<string, number> {
  const out = new Map<string, number>();
  const walk = (list: readonly GPiece[]): void => {
    for (const p of list) {
      out.set(p.name, out.size + 2);
      if (p.kind === "group") walk(p.children);
    }
  };
  walk(pieces);
  return out;
}
