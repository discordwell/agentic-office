// The package of a generated deck: parts in a fixed order, relationships numbered in the order they are asked for,
// fixed archive dates and compression (reference/ooxml.ts writePackage), so the same deck always gives the same bytes.
import { encodeXml, writePackage } from "../../reference/ooxml.ts";
import { escAttr } from "../../reference/xml.ts";
import { CLR_MAP, DECL, LAYOUTS, layoutXml, masterXml, themeXml } from "./masters.ts";
import { chartWorkbook, chartXml, pngOf } from "./media.ts";
import type { GDeck, GPiece } from "./model.ts";
import {
  appXml,
  contentTypesXml,
  coreXml,
  PRES_PROPS,
  presentationXml,
  slideRid,
  TABLE_STYLES,
  VIEW_PROPS,
} from "./parts.ts";
import { pieceIds, REL } from "./shapes.ts";
import { notesMasterXml, notesSlideXml, slideXml } from "./slide.ts";

const CORE_REL =
  "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties";
type Rel = readonly [id: string, type: string, target: string, external: boolean];

function relsXml(list: readonly Rel[]): string {
  const items = list.map(([id, type, target, external]) => {
    const full = type.startsWith("http") ? type : `${REL}/${type}`;
    const mode = external ? ' TargetMode="External"' : "";
    return `<Relationship Id="${id}" Type="${full}" Target="${escAttr(target)}"${mode}/>`;
  });
  return `${DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items.join("")}</Relationships>`;
}

const relsOf = (part: string): string => {
  const at = part.lastIndexOf("/");
  return `${part.slice(0, at)}/_rels/${part.slice(at + 1)}.rels`;
};

function texts(pieces: readonly GPiece[]): string[] {
  return pieces.flatMap((p) =>
    p.kind === "group"
      ? texts(p.children)
      : p.kind === "shape"
        ? (p.body?.paras ?? []).map((q) => q.runs.map((r) => r.text).join(""))
        : [],
  );
}

class Parts {
  readonly names: string[] = [];
  readonly data = new Map<string, Uint8Array>();
  add(name: string, xml: string | Uint8Array): void {
    this.names.push(name);
    this.data.set(name, typeof xml === "string" ? encodeXml(xml) : xml);
  }
  rels(part: string, list: readonly Rel[]): void {
    this.add(relsOf(part), relsXml(list));
  }
}

function slides(deck: GDeck, out: Parts): void {
  let notes = 0;
  deck.slides.forEach((slide, i) => {
    const part = `ppt/slides/slide${i + 1}.xml`;
    const layout = LAYOUTS.findIndex((l) => l.name === slide.layout) + 1;
    const rels: Rel[] = [
      ["rId1", "slideLayout", `../slideLayouts/slideLayout${layout}.xml`, false],
    ];
    const ctx = {
      ids: pieceIds(slide.pieces),
      rel: (type: string, target: string, external = false): string => {
        const hit = rels.find((r) => r[1] === type && r[2] === target && r[3] === external);
        if (hit !== undefined) return hit[0];
        const id = `rId${rels.length + 1}`;
        rels.push([id, type, target, external]);
        return id;
      },
      slideTarget: (n: number): string => `slide${n + 1}.xml`,
      mediaTarget: (n: number): string => `../media/image${n + 1}.png`,
      chartTarget: (n: number): string => `../charts/chart${n + 1}.xml`,
    };
    const xml = slideXml(slide, ctx);
    if (slide.notes !== undefined) {
      notes++;
      rels.push([
        `rId${rels.length + 1}`,
        "notesSlide",
        `../notesSlides/notesSlide${notes}.xml`,
        false,
      ]);
    }
    out.add(part, xml);
    out.rels(part, rels);
    if (slide.notes !== undefined) {
      const notesPart = `ppt/notesSlides/notesSlide${notes}.xml`;
      out.add(notesPart, notesSlideXml(slide.notes));
      out.rels(notesPart, [
        ["rId1", "notesMaster", "../notesMasters/notesMaster1.xml", false],
        ["rId2", "slide", `../slides/slide${i + 1}.xml`, false],
      ]);
    }
  });
}

export function writePptx(deck: GDeck): Uint8Array {
  const out = new Parts();
  const notesMasterRid = slideRid(deck.slides.length);
  const notes = deck.slides.filter((s) => s.notes !== undefined).length;
  const paras = deck.slides.flatMap((s) => texts(s.pieces));
  const words = paras.reduce((n, t) => n + t.split(/\s+/).filter((w) => w !== "").length, 0);
  const body = new Parts();
  body.add("docProps/app.xml", appXml(deck, notes, paras.length, words));
  body.add("docProps/core.xml", coreXml(deck.title));
  body.add("ppt/presentation.xml", presentationXml(deck, notesMasterRid));
  const n = deck.slides.length;
  body.rels("ppt/presentation.xml", [
    ["rId1", "slideMaster", "slideMasters/slideMaster1.xml", false],
    ...deck.slides.map((_, i): Rel => [slideRid(i), "slide", `slides/slide${i + 1}.xml`, false]),
    [notesMasterRid, "notesMaster", "notesMasters/notesMaster1.xml", false],
    [`rId${n + 3}`, "presProps", "presProps.xml", false],
    [`rId${n + 4}`, "viewProps", "viewProps.xml", false],
    [`rId${n + 5}`, "theme", "theme/theme1.xml", false],
    [`rId${n + 6}`, "tableStyles", "tableStyles.xml", false],
  ]);
  body.add("ppt/presProps.xml", PRES_PROPS);
  body.add("ppt/viewProps.xml", VIEW_PROPS);
  body.add("ppt/tableStyles.xml", TABLE_STYLES);
  body.add("ppt/theme/theme1.xml", themeXml(deck.theme));
  body.add("ppt/theme/theme2.xml", themeXml(deck.theme));
  body.add("ppt/slideMasters/slideMaster1.xml", masterXml(deck.footerStyles === true));
  body.rels("ppt/slideMasters/slideMaster1.xml", [
    ...LAYOUTS.map((_, i): Rel => [
      `rId${i + 1}`,
      "slideLayout",
      `../slideLayouts/slideLayout${i + 1}.xml`,
      false,
    ]),
    [`rId${LAYOUTS.length + 1}`, "theme", "../theme/theme1.xml", false],
  ]);
  LAYOUTS.forEach((l, i) => {
    const part = `ppt/slideLayouts/slideLayout${i + 1}.xml`;
    body.add(part, layoutXml(l.name, deck.sectionTitleSize));
    body.rels(part, [["rId1", "slideMaster", "../slideMasters/slideMaster1.xml", false]]);
  });
  body.add("ppt/notesMasters/notesMaster1.xml", notesMasterXml(CLR_MAP));
  body.rels("ppt/notesMasters/notesMaster1.xml", [["rId1", "theme", "../theme/theme2.xml", false]]);
  slides(deck, body);
  deck.charts.forEach((c, i) => {
    const part = `ppt/charts/chart${i + 1}.xml`;
    body.add(part, chartXml(c));
    body.rels(part, [
      ["rId1", "package", `../embeddings/Microsoft_Excel_Worksheet${i + 1}.xlsx`, false],
    ]);
    body.add(`ppt/embeddings/Microsoft_Excel_Worksheet${i + 1}.xlsx`, chartWorkbook(c));
  });
  deck.media.forEach((m, i) => body.add(`ppt/media/image${i + 1}.png`, pngOf(m)));
  out.add("[Content_Types].xml", contentTypesXml(body.names));
  out.add(
    "_rels/.rels",
    relsXml([
      ["rId1", "officeDocument", "ppt/presentation.xml", false],
      ["rId2", CORE_REL, "docProps/core.xml", false],
      ["rId3", "extended-properties", "docProps/app.xml", false],
    ]),
  );
  for (const name of body.names) out.add(name, body.data.get(name) ?? new Uint8Array());
  return writePackage(out.names, out.data);
}
