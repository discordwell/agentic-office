// A new piece's line as people type its box and its block's name, as the folder writes them: `text box at x 1in, y 2in, w 5in,
// h 0.6in`, `text box (x: 1 · y: 2 · width: 5 · height: 0.6)`, a rule across the slide with no height, `bar chart`,
// and `cards` or `steps` with `- ` items under it, which is a `pieces` block. Read as they stand, those with no box a save
// knows were words of the block above them, the speaker notes among these.
import { holdsBox } from "@agentic-office/service/ao/deck";

const INCHES: Readonly<Record<string, number>> = { i: 1, '"': 1, "”": 1, c: 1 / 2.54, m: 1 / 25.4, p: 1 / 72 };
const side = (names: string): string => String.raw`(?:${names})(?: ?[:=])? ?(-?\d*\.?\d+|center|centre|middle)(?: ?(in|inch|inches|"|”|cm|mm|pt))?`;
const GAP = "[ ,;·]+";
const LEAD = String.raw`^([A-Za-z](?:(?!: ).)*?)(?: ?[,·:]| at| in)*? *[([]?(?:at )?`;
const BOX = new RegExp(`${LEAD}${["x|left", "y|top", "w|width", "h|height"].map(side).join(GAP)}[)\\]]?(?=$|[ :,])[ ,]*(?:· )?`, "iu");
/** `divider · x 1.00 y 3.00 w 8.00`: a rule has no height. */
const RULE = /^((?:line|divider|separator|(?:horizontal )?rule|horizontal line)\b.*? x \S+ y \S+ w [\d.]+)(?! h\b)(?=$|[ :])/iu;

const inches = (n = "", unit = "in"): string => {
  const v = Number(n) * (INCHES[unit[0]?.toLowerCase() ?? "i"] ?? 1);
  return Number.isNaN(v) ? n.toLowerCase() : v.toFixed(2);
};

/** One line with its box so, any other as it is. */
export function boxTyped(line: string): string {
  const ruled = holdsBox(line) ? line : line.replace(RULE, "$1 h 0.00");
  const m = holdsBox(ruled) ? null : BOX.exec(ruled);
  if (m === null) return ruled;
  const [all, lead = "", x, xu, y, yu, w, wu, h, hu] = m;
  const rest = ruled.slice(all.length);
  const box = `x ${inches(x, xu)} y ${inches(y, yu)} w ${inches(w, wu)} h ${inches(h, hu)}`;
  return `${lead} · ${box}${rest === "" || rest.startsWith(":") ? rest : ` · ${rest}`}`;
}

const CHART = /^(bar|column|line|pie) (?:chart|graph)(?=$|[ :])/iu;
/** The names people give a row of pieces, each drawn in a box. */
const BLOCK = /^(?:cards|columns|tiles|steps|boxes|process|timeline)(?=:?$| · )/iu;
const ITEM = /^\s+- /u;
const KEYED = /^\s+- (?:label|heading|title|stat|text|icon|number): /u;

/** The lines with such a chart's and such a block's line by the folder's name; `places`: the layout's own, which are those. */
export function blocksTyped(lines: readonly string[], places: readonly string[]): string[] {
  return lines.map((l, k) => {
    const under = lines[k + 1] ?? "";
    if (CHART.test(l) && /^\s+\S/u.test(under)) return l.replace(CHART, (_, kind: string) => `chart ${kind.toLowerCase()}`).replace(/:$/u, "");
    const name = BLOCK.exec(l)?.[0] ?? "";
    if (name === "" || places.includes(name.toLowerCase()) || !ITEM.test(under)) return l;
    return `pieces · ${name.toLowerCase() === "timeline" ? "timeline" : "row"}${l.slice(name.length).replace(/:$/u, "")}`;
  });
}

/** The items of a `pieces` block with no key, `- Scrape`, each its piece's heading; those that hold a colon stay as they are. */
export function itemsKeyed(lines: readonly string[]): string[] {
  const out = [...lines];
  lines.forEach((l, k) => {
    if (!/^pieces\b/u.test(l)) return;
    let end = k + 1;
    while (end < lines.length && ITEM.test(lines[end] ?? "")) end++;
    const items = lines.slice(k + 1, end);
    if (items.length === 0 || /^\s+\S/u.test(lines[end] ?? "") || items.some((i) => i.includes(": ") || KEYED.test(i))) return;
    items.forEach((i, n) => (out[k + 1 + n] = i.replace(/- (?:\*\*(.+)\*\*|(.+))$/u, (_, b?: string, w?: string) => `- heading: ${b ?? w ?? ""}`)));
  });
  return out;
}
