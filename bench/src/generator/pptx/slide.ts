// A slide part (ECMA-376 Part 1), its notes slide, its transition and its timing: one main sequence of click groups,
// where a body built by paragraph gets one click per paragraph and a p:bldP of build "p", an effect "with previous"
// joins the click group before it, and a text shape animated whole gets a p:bldP with animBg.
import { escText } from "../../reference/xml.ts";
import { DECL, NS3 } from "./masters.ts";
import type { GAnim, GPiece, GSlide } from "./model.ts";
import { pieceXml, type SlideContext } from "./shapes.ts";

const HEAD =
  '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
  '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>';

function find(pieces: readonly GPiece[], name: string): GPiece | undefined {
  for (const p of pieces) {
    if (p.name === name) return p;
    if (p.kind === "group") {
      const hit = find(p.children, name);
      if (hit !== undefined) return hit;
    }
  }
  return undefined;
}

const paragraphs = (p: GPiece | undefined): number =>
  p?.kind === "shape" ? (p.body?.paras.length ?? 0) : 0;

interface Effect {
  readonly spid: number;
  readonly para: number | null;
}

/** An appear entrance on spid, on paragraph `para` when given; the first of its click group starts on the click. */
function effectXml(next: () => number, e: Effect, first: boolean): string {
  const target =
    e.para === null
      ? `<p:spTgt spid="${e.spid}"/>`
      : `<p:spTgt spid="${e.spid}"><p:txEl><p:pRg st="${e.para}" end="${e.para}"/></p:txEl></p:spTgt>`;
  const effect = next();
  const set = next();
  const node = first ? "clickEffect" : "withEffect";
  return (
    `<p:par><p:cTn id="${effect}" presetID="1" presetClass="entr" presetSubtype="0" fill="hold" grpId="0" nodeType="${node}">` +
    '<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:set><p:cBhvr>' +
    `<p:cTn id="${set}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>` +
    `<p:tgtEl>${target}</p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>` +
    '<p:to><p:strVal val="visible"/></p:to></p:set></p:childTnLst></p:cTn></p:par>'
  );
}

/** One click group: the effects that start together on one click. */
function click(next: () => number, effects: readonly Effect[]): string {
  const outer = next();
  const mid = next();
  return (
    `<p:par><p:cTn id="${outer}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst>` +
    `<p:par><p:cTn id="${mid}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>` +
    effects.map((e, i) => effectXml(next, e, i === 0)).join("") +
    "</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>"
  );
}

export function timingXml(
  slide: GSlide,
  ids: ReadonlyMap<string, number>,
  anims: readonly GAnim[],
): string {
  if (anims.length === 0) return "";
  const groups: Effect[][] = [];
  const builds: string[] = [];
  for (const a of anims) {
    const spid = ids.get(a.piece) ?? 0;
    const piece = find(slide.pieces, a.piece);
    if (a.by === "paragraph") {
      for (let i = 0; i < paragraphs(piece); i++) groups.push([{ spid, para: i }]);
      builds.push(`<p:bldP spid="${spid}" grpId="0" build="p"/>`);
    } else {
      const last = groups.at(-1);
      if (a.withPrevious === true && last !== undefined) last.push({ spid, para: null });
      else groups.push([{ spid, para: null }]);
      if (piece?.kind === "shape" && piece.body !== undefined)
        builds.push(`<p:bldP spid="${spid}" grpId="0" animBg="1"/>`);
    }
  }
  let id = 2;
  const next = (): number => ++id;
  const seq =
    '<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq">' +
    `<p:childTnLst>${groups.map((g) => click(next, g)).join("")}</p:childTnLst></p:cTn>` +
    '<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>' +
    '<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>';
  return (
    '<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">' +
    `<p:childTnLst>${seq}</p:childTnLst></p:cTn></p:par></p:tnLst>` +
    `${builds.length === 0 ? "" : `<p:bldLst>${builds.join("")}</p:bldLst>`}</p:timing>`
  );
}

const DARK_MAP =
  '<a:overrideClrMapping bg1="dk1" tx1="lt1" bg2="dk2" tx2="lt2" accent1="accent1" accent2="accent2" accent3="accent3" ' +
  'accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>';

export function slideXml(slide: GSlide, ctx: SlideContext): string {
  const pieces = slide.pieces.map((p) => pieceXml(p, ctx)).join("");
  const show = slide.hidden === true ? ' show="0"' : "";
  const transition =
    slide.transition === undefined
      ? ""
      : `<p:transition spd="med"><p:${slide.transition}/></p:transition>`;
  return (
    `${DECL}<p:sld ${NS3}${show}><p:cSld><p:spTree>${HEAD}${pieces}</p:spTree></p:cSld>` +
    `<p:clrMapOvr>${slide.darkColorMap === true ? DARK_MAP : "<a:masterClrMapping/>"}</p:clrMapOvr>` +
    `${transition}${timingXml(slide, ctx.ids, slide.animate ?? [])}</p:sld>`
  );
}

const notesPh = (id: number, name: string, ph: string, body: string): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>` +
  `<p:nvPr><p:ph ${ph}/></p:nvPr></p:nvSpPr><p:spPr/>${body}</p:sp>`;

export function notesSlideXml(lines: readonly string[]): string {
  const paras = lines
    .map((l) => `<a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>${escText(l)}</a:t></a:r></a:p>`)
    .join("");
  return (
    `${DECL}<p:notes ${NS3}><p:cSld><p:spTree>${HEAD}` +
    notesPh(2, "Slide Image Placeholder 1", 'type="sldImg"', "") +
    notesPh(
      3,
      "Notes Placeholder 2",
      'type="body" idx="1"',
      `<p:txBody><a:bodyPr/><a:lstStyle/>${paras}</p:txBody>`,
    ) +
    "</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>"
  );
}

export function notesMasterXml(clrMap: string): string {
  const body =
    '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody>';
  const at = (x: number, y: number, w: number, h: number): string =>
    `<p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></a:xfrm></p:spPr>`;
  const ph = (id: number, name: string, attrs: string, spPr: string, text: string): string =>
    `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>` +
    `<p:nvPr><p:ph ${attrs}/></p:nvPr></p:nvSpPr>${spPr}${text}</p:sp>`;
  return (
    `${DECL}<p:notesMaster ${NS3}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree>${HEAD}` +
    ph(
      2,
      "Slide Image Placeholder 1",
      'type="sldImg" idx="2"',
      at(381_000, 685_800, 6_096_000, 3_429_000),
      "",
    ) +
    ph(
      3,
      "Notes Placeholder 2",
      'type="body" sz="quarter" idx="3"',
      at(685_800, 4_400_550, 5_486_400, 3_600_450),
      body,
    ) +
    `</p:spTree></p:cSld><p:clrMap ${clrMap}/>` +
    '<p:notesStyle><a:lvl1pPr marL="0" algn="l"><a:defRPr sz="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill>' +
    '<a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr></p:notesStyle></p:notesMaster>'
  );
}
