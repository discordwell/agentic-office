// A fixture deck opened as a session holds it: the package, its model, and anchors drawn from a fixed stream, so every
// run draws the same anchors. repacked() changes a fixture package's parts and adds parts the fixture lacks.
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { mintInitialDeckAnchors } from "../anchors/deck-mint.ts";
import { DEFAULT_LIMITS, openPackage } from "../opc/index.ts";
import type { DeckState } from "../pieces/state.ts";
import { readDeck } from "./index.ts";

/** A fixed linear congruential stream. */
function entropy(): { bytes: (n: number) => Uint8Array } {
  let x = 11;
  return {
    bytes: (n) =>
      Uint8Array.from({ length: n }, () => {
        x = (Math.imul(x, 1_103_515_245) + 12_345) >>> 0;
        return x >>> 24;
      }),
  };
}

export function openDeckState(bytes: Uint8Array): DeckState {
  const r = openPackage(bytes, DEFAULT_LIMITS, ["presentation"]);
  if (!r.ok) throw new Error(r.refusal.reason);
  const m = readDeck(r.doc);
  if (!m.ok) throw new Error(m.refusal.reason);
  return { doc: r.doc, deck: m.model, anchors: mintInitialDeckAnchors(m.model, entropy()) };
}

/** The package with each named zip entry's text passed through its change, and each new part added with its type. */
export function repacked(
  bytes: Uint8Array,
  change: Readonly<Record<string, (xml: string) => string>>,
  add: Readonly<Record<string, { readonly xml: string; readonly type: string }>> = {},
): Uint8Array {
  const files = unzipSync(bytes);
  const text = (name: string): string => {
    const b = files[name];
    if (b === undefined) throw new Error(`no ${name} in the package`);
    return strFromU8(b);
  };
  for (const [name, f] of Object.entries(change)) files[name] = strToU8(f(text(name)));
  const types = Object.entries(add)
    .map(([name, p]) => `<Override PartName="/${name}" ContentType="${p.type}"/>`)
    .join("");
  const ct = text("[Content_Types].xml").replace("</Types>", `${types}</Types>`);
  files["[Content_Types].xml"] = strToU8(ct);
  for (const [name, p] of Object.entries(add)) files[name] = strToU8(p.xml);
  return zipSync(files, { level: 0 });
}

/** A change that adds one relationship to a .rels part. */
export const related =
  (id: string, type: string, target: string) =>
  (xml: string): string =>
    xml.replace(
      "</Relationships>",
      `<Relationship Id="${id}" Type="${type}" Target="${target}"/></Relationships>`,
    );

const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/** A chart's frame on a slide, its c:chart naming rIdC, the relationship withChart adds. */
export const CHART_FRAME =
  '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="Chart 3" descr="Reasons for exceptions"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="914400" y="914400"/><a:ext cx="5486400" cy="3200400"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rIdC"/></a:graphicData></a:graphic></p:graphicFrame>';

/** A fixture package whose slide 1 relates rIdC to ppt/charts/chart1.xml, which holds `xml`. */
export function withChart(bytes: Uint8Array, xml: string): Uint8Array {
  return repacked(
    bytes,
    { "ppt/slides/_rels/slide1.xml.rels": related("rIdC", `${REL}/chart`, "../charts/chart1.xml") },
    {
      "ppt/charts/chart1.xml": {
        xml,
        type: "application/vnd.openxmlformats-officedocument.drawingml.chart+xml",
      },
    },
  );
}
