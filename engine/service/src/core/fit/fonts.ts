// The engine's FontMetricsSource, over the packs' generated table. A Microsoft name of a pack is drawn with its
// clone, same widths (Cambria's are Caladea 1.002's; an older copy of it is narrower); the clone's own name is drawn
// exactly; Calibri Light is drawn with Carlito Regular, whose widths differ; any other face is measured with the class fallback, a substitute. Pack 2's faces are measured with
// their clones, though a renderer that lacks them draws them with other faces. No pack holds East Asian letters, whose
// widths any face of theirs shares (east-asian.ts).
import type { FaceAnswer, FaceMetrics, FontMetricsSource } from "@agentic-office/contracts";
import type { Sha256 } from "@agentic-office/types";
import { classOf, type FaceClass } from "./classes.ts";
import { letterEm } from "./east-asian.ts";
import table from "./metrics.generated.json" with { type: "json" };

interface FaceRow {
  readonly microsoft: string;
  readonly family: string;
  readonly bold: boolean;
  readonly italic: boolean;
  readonly class: string;
  readonly version: string;
  readonly widthsEqual: boolean;
  readonly heightsEqual: boolean;
  readonly unitsPerEm: number;
  readonly winAscent: number;
  readonly winDescent: number;
  readonly advances: string;
}

/** A face of the table with its advances by code point. */
export interface PackFace {
  readonly row: FaceRow;
  readonly metrics: FaceMetrics;
}

const FALLBACK: Readonly<Record<FaceClass, string>> = {
  sans: "liberation sans",
  serif: "liberation serif",
  mono: "liberation mono",
};
/** Names the engine draws with a pack face whose widths are not the named face's. */
const DRAWN_UNEQUAL: ReadonlyMap<string, string> = new Map([["calibri light", "carlito"]]);
/**
 * Faces in a style, as "name|bi", whose substitute here measures wider than the face on every run of 20 characters
 * or more that PowerPoint drew in them (its PDF exports, 15 runs).
 */
const MEASURED_WIDER: ReadonlyMap<string, string> = new Map([
  ["segoe ui semilight|i", "liberation sans"],
]);

/** Whether the substitute drawing a face in a style measures wider than the face: it takes no more lines. */
export function measuredWider(
  name: string,
  bold: boolean,
  italic: boolean,
  drawnWith: string,
): boolean {
  const by = MEASURED_WIDER.get(
    `${name.trim().toLowerCase()}|${bold ? "b" : ""}${italic ? "i" : ""}`,
  );
  return by !== undefined && drawnWith.replace(/\s+[\d.]+$/u, "").toLowerCase() === by;
}

function decode(row: FaceRow, ranges: readonly (readonly number[])[]): PackFace {
  const values = row.advances.split(" ");
  const byCode = new Map<number, number>();
  let i = 0;
  for (const [first = 0, count = 0] of ranges) {
    for (let k = 0; k < count; k++, i++) {
      const v = values[i];
      if (v !== undefined && v !== "-") byCode.set(first + k, Number(v));
    }
  }
  return {
    row,
    metrics: {
      unitsPerEm: row.unitsPerEm,
      winAscent: row.winAscent,
      winDescent: row.winDescent,
      advance: (cp) => {
        const own = byCode.get(cp);
        if (own !== undefined) return own;
        const em = letterEm(String.fromCodePoint(cp));
        return em === null ? null : em * row.unitsPerEm;
      },
    },
  };
}

const styleKey = (name: string, bold: boolean, italic: boolean): string =>
  `${name.trim().toLowerCase()}|${bold ? "b" : ""}${italic ? "i" : ""}`;

function index(): { byName: Map<string, PackFace>; sha256: Sha256 } {
  const byName = new Map<string, PackFace>();
  for (const row of table.faces as readonly FaceRow[]) {
    const face = decode(row, table.ranges);
    byName.set(styleKey(row.microsoft, row.bold, row.italic), face);
    byName.set(styleKey(row.family, row.bold, row.italic), face);
  }
  return { byName, sha256: table.sha256 as Sha256 };
}

let built: ReturnType<typeof index> | null = null;
const tableIndex = (): ReturnType<typeof index> => (built ??= index());

/** The pack face of this name and style, by its Microsoft name or its own; null for a name pack 1 lacks. */
export function packFace(name: string, bold: boolean, italic: boolean): PackFace | null {
  return tableIndex().byName.get(styleKey(name, bold, italic)) ?? null;
}

function answer(face: PackFace, exact: boolean): FaceAnswer {
  return {
    status: exact ? "exact" : "same_widths",
    drawnWith: `${face.row.family} ${face.row.version}`,
    metrics: face.metrics,
    widthsEqual: face.row.widthsEqual,
    heightsEqual: face.row.heightsEqual,
    subsetEmbedded: false,
  };
}

function substitute(face: PackFace, heightsEqual: boolean): FaceAnswer {
  return {
    status: "substitute",
    drawnWith: `${face.row.family} ${face.row.version}`,
    metrics: face.metrics,
    widthsEqual: false,
    heightsEqual,
    subsetEmbedded: false,
  };
}

function lookup(name: string, bold: boolean, italic: boolean): PackFace {
  const face = packFace(name, bold, italic);
  if (face === null) throw new Error(`the metrics table has no ${name}`);
  return face;
}

/** Pack 1's source. subsetEmbedded is never set here: the source does not see the deck. */
export function packMetrics(): FontMetricsSource {
  return {
    table: tableIndex().sha256,
    face(name, bold, italic, family) {
      const own = packFace(name, bold, italic);
      if (own !== null)
        return answer(own, own.row.family.toLowerCase() === name.trim().toLowerCase());
      const drawn = DRAWN_UNEQUAL.get(name.trim().toLowerCase());
      if (drawn !== undefined) return substitute(lookup(drawn, bold, italic), true);
      return substitute(lookup(FALLBACK[classOf(name, family)], bold, italic), false);
    },
  };
}

/** The class fallback's metrics, which measure a character the drawn face has no advance for. */
export function fallbackMetrics(name: string, bold: boolean, italic: boolean): FaceMetrics {
  return lookup(FALLBACK[classOf(name, null)], bold, italic).metrics;
}
