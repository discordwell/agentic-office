// A picture's markup as Word writes it: a new one's drawing in the line, and another size or another file's picture for
// one the document has. Word tracks neither, so set_picture is direct in either mode; a new picture is part of its
// paragraph's insertion.
import type { PlacedPicture } from "../ops/new-picture.ts";
import type { Plan } from "../ops/plan.ts";
import type { InsertPlan } from "../ops/insert.ts";
import { altLabel } from "@agentic-office/contracts/marks";
import { pictureLabel } from "../ops/new-picture.ts";
import { shownText } from "../projection/box-words.ts";
import { atomToken } from "../projection/coverage.ts";
import { withStyleSize } from "../wml/frames.ts";
import type { Named } from "../wml/index.ts";
import { attributesOf, elementRange, escapeAttribute, namespaceOf, type XmlSplice } from "../xml/index.ts";
import type { ConstructState } from "./host.ts";
import { pictureAtoms } from "./write-alt.ts";
import { relateMedia } from "./media.ts";
import type { PicturePlan } from "./picture.ts";
import { markupAt } from "./xml.ts";

const EMU = 12_700;
const emu = (points: number): string => String(Math.round(points * EMU));
const SVG_EXT = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}";
const SVG_NS = "http://schemas.microsoft.com/office/drawing/2016/SVG/main";

/** The namespaces of a drawing in a part whose WordprocessingML is of namespace `w`, Strict's for a Strict file. */
function namespaces(w: string): Readonly<Record<"wp" | "a" | "pic" | "r", string>> {
  if (w.startsWith("http://purl.oclc.org/ooxml/")) {
    const strict = "http://purl.oclc.org/ooxml";
    return { wp: `${strict}/drawingml/wordprocessingDrawing`, a: `${strict}/drawingml/main`, pic: `${strict}/drawingml/picture`, r: `${strict}/officeDocument/relationships` };
  }
  const open = "http://schemas.openxmlformats.org";
  return { wp: `${open}/drawingml/2006/wordprocessingDrawing`, a: `${open}/drawingml/2006/main`, pic: `${open}/drawingml/2006/picture`, r: `${open}/officeDocument/2006/relationships` };
}

const svgOf = (a: string, r: string, rel: string): string =>
  `<${a}:extLst><${a}:ext uri="${SVG_EXT}"><asvg:svgBlip xmlns:asvg="${SVG_NS}" ${r}:embed="${rel}"/></${a}:ext></${a}:extLst>`;

const SVG = { ext: "svg", type: "image/svg+xml" };

/** The run that shows a new picture, in the part of `plan`. */
function pictureRun(s: ConstructState, plan: InsertPlan, p: PlacedPicture): string {
  const { n } = s.host.part(plan.part);
  const w = markupAt(n, plan.element).w;
  const ns = namespaces(namespaceOf(n.t, n.t.root) ?? "");
  const rel = relateMedia(s, plan.part, p.image);
  const svg = p.svg === null ? "" : svgOf("a", "r", relateMedia(s, plan.part, { ...SVG, bytes: p.svg }));
  const [cx, cy] = [emu(p.width), emu(p.height)];
  const names = `id="${p.id}" name="${escapeAttribute(p.name)}" descr="${escapeAttribute(p.alt)}"`;
  const blip = svg === "" ? `<a:blip r:embed="${rel}"/>` : `<a:blip r:embed="${rel}">${svg}</a:blip>`;
  return (
    `<${w.el("r")}><${w.el("rPr")}><${w.el("noProof")}/></${w.el("rPr")}><${w.el("drawing")}>` +
    `<wp:inline xmlns:wp="${ns.wp}" xmlns:a="${ns.a}" xmlns:pic="${ns.pic}" xmlns:r="${ns.r}" distT="0" distB="0" distL="0" distR="0">` +
    `<wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr ${names}/>` +
    `<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>` +
    `<a:graphic><a:graphicData uri="${ns.pic}"><pic:pic><pic:nvPicPr><pic:cNvPr ${names}/><pic:cNvPicPr><a:picLocks noChangeAspect="1"/></pic:cNvPicPr></pic:nvPicPr>` +
    `<pic:blipFill>${blip}<a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
    `</pic:pic></a:graphicData></a:graphic></wp:inline></${w.el("drawing")}></${w.el("r")}>`
  );
}

/** The plans with each new picture's token given its markup, its files related from the part it goes in. */
export function withPictures(s: ConstructState, plans: readonly Plan[]): readonly Plan[] {
  return plans.map((p) => {
    if (p.k !== "insert" || p.blocks.every((b) => b.picture === undefined)) return p;
    const blocks = p.blocks.map((b) =>
      b.picture === undefined ? b : { ...b, copies: new Map([[b.text, pictureRun(s, p, b.picture)]]) },
    );
    return { ...p, blocks };
  });
}

/** Attribute `name` of element `el` made `value`; one of a namespace is named by its canonical prefix. */
function set(n: Named, el: number, name: string, value: string): XmlSplice[] {
  const canonical = (x: string): string => x.replace(/^[^:]+/u, (p) => (x.includes(":") ? (n.scope[el]?.get(p) ?? p) : p));
  const held = attributesOf(n.t, el).find((a) => canonical(a.name) === name);
  return held === undefined ? [] : [{ from: held.valueStart, to: held.valueEnd, text: escapeAttribute(value) }];
}

function sizeSplices(n: Named, plan: PicturePlan): XmlSplice[] {
  const { frame, width, height } = plan;
  if (width === frame.width && height === frame.height) return [];
  if (frame.k === "vml") return set(n, frame.shape, "style", withStyleSize(frame.style, width, height));
  const [x, y] = [frame.width === 0 ? 1 : width / frame.width, frame.height === 0 ? 1 : height / frame.height];
  const own = frame.ext < 0 ? [] : attributesOf(n.t, frame.ext);
  const scaled = (name: string, by: number): XmlSplice[] => {
    const was = Number(own.find((a) => a.name === name)?.raw ?? NaN);
    return Number.isFinite(was) ? set(n, frame.ext, name, String(Math.round(was * by))) : [];
  };
  return [
    ...set(n, frame.extent, "cx", emu(width)),
    ...set(n, frame.extent, "cy", emu(height)),
    ...scaled("cx", x),
    ...scaled("cy", y),
    // A share of the page it is held to would undo the size.
    ...frame.relative.map((el) => ({ ...elementRange(n.t, el), text: "" })),
  ];
}

/** What cuts a picture's sides so that the whole of it shows in a frame of another shape, in thousandths of a percent. */
function fitting(plan: PicturePlan): readonly [across: number, down: number] {
  if (plan.image === null) return [0, 0];
  const [frame, own] = [plan.width / plan.height, plan.image.width / plan.image.height];
  const over = (by: number): number => (by < 1.01 ? 0 : -Math.round(((by - 1) / 2) * 100_000));
  return [over(frame / own), over(own / frame)];
}

function imageSplices(s: ConstructState, n: Named, plan: PicturePlan): XmlSplice[] {
  const { image, svg, frame } = plan;
  if (image === null) return [];
  const part = plan.target.story.story.part;
  const rel = relateMedia(s, part, image);
  const [across, down] = fitting(plan);
  if (frame.k === "vml") {
    const crops = attributesOf(n.t, frame.image).filter((a) => /^crop/u.test(a.name));
    const cut = (names: readonly string[], by: number): string =>
      by === 0 ? "" : names.map((name) => ` ${name}="${by / 100_000}"`).join("");
    const at = n.t.nameEnd[frame.image] ?? 0;
    return [
      ...set(n, frame.image, "r:id", rel),
      ...crops.map((a) => ({ from: a.valueStart - a.name.length - 2, to: a.valueEnd + 1, text: "" })),
      { from: at, to: at, text: `${cut(["cropleft", "cropright"], across)}${cut(["croptop", "cropbottom"], down)}` },
    ];
  }
  const { from, to } = elementRange(n.t, frame.blip);
  const name = n.t.source.slice((n.t.start[frame.blip] ?? 0) + 1, n.t.nameEnd[frame.blip]);
  const a = name.slice(0, name.indexOf(":"));
  const r = [...(n.scope[frame.blip] ?? [])].find(([p, c]) => c === "r" && p !== "")?.[0] ?? "r";
  // What the picture is drawn with, as a fade or a duotone, stays; what is of the old picture's own bytes goes.
  const kept = frame.effects.map((el) => n.t.source.slice(elementRange(n.t, el).from, elementRange(n.t, el).to)).join("");
  const more = svg === null ? "" : svgOf(a, r, relateMedia(s, part, { ...SVG, bytes: svg }));
  const declares = r === "r" && ![...(n.scope[frame.blip] ?? [])].some(([p]) => p === "r");
  const open = `<${name}${declares ? ` xmlns:r="${namespaces(namespaceOf(n.t, n.t.root) ?? "").r}"` : ""} ${r}:embed="${rel}"`;
  const crop = across === 0 && down === 0 ? "" : `<${a}:srcRect l="${across}" t="${down}" r="${across}" b="${down}"/>`;
  return [
    { from, to, text: `${kept === "" && more === "" ? `${open}/>` : `${open}>${kept}${more}</${name}>`}${crop}` },
    ...(frame.crop < 0 ? [] : [{ ...elementRange(n.t, frame.crop), text: "" }]),
  ];
}

export function writePicture(s: ConstructState, plan: PicturePlan): void {
  const { n, splices } = s.host.part(plan.target.story.story.part);
  const after = `${plan.width} × ${plan.height}${plan.image === null ? "" : ", another picture"}`;
  splices.push(...sizeSplices(n, plan), ...imageSplices(s, n, plan));
  // Another file may have print colours, which the line says, or none where the old one had.
  const { picture, para, nth } = plan;
  const token = (label: string): string => atomToken(`${label}, ${altLabel(picture.alt)}`);
  const now = plan.image === null ? picture.label : pictureLabel(picture.label.replace(/, print colours .*$/u, ""), plan.image);
  const seg = para === null || now === picture.label ? undefined : pictureAtoms(para, s.host.wdoc, n)[nth - 1];
  const region = seg === undefined ? null : { from: seg.from, to: seg.to, text: token(now) };
  s.region(plan.target.anchor, plan.op, shownText(plan.target.block.body), region);
  s.declare({ op: plan.op, kind: "control", on: plan.target.anchor, key: "", before: `${plan.frame.width} × ${plan.frame.height}`, after });
}
