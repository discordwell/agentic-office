// Figures keep the deck's rounding: a number a save writes into slide text, a table or a chart's points, with more
// decimal places than the number it replaced, or than the deck gives that measure elsewhere (a percent and a point
// change alike, money in thousands, millions or billions by its scale), is named in the receipt, as "up 2.4 points"
// beside "64% from 62%" reads finer than the deck; a chart's point is finer only than its series' finest. Words on a
// line the save left as it was are not the save's.

/** A measure a deck rounds alike: percents and point changes together, money by its currency and scale. */
type Measure = string;

interface Figure {
  readonly text: string;
  readonly measure: Measure | null;
  readonly places: number;
}

// A point change is "points" or "pp", never "pt", which is a type size.
const FIGURE =
  /([$£€¥])?\s?(?<![\p{L}\p{N}_.])(\d[\d,]*)(?:\.(\d+))?(?:\s?(%|per ?cent\b|percentage points?\b|points?\b|pp\b|k\b|K\b|m\b|M\b|bn\b|thousand\b|million\b|billion\b))?/gu;
const SCALES: Readonly<Record<string, string>> = {
  k: "thousands",
  K: "thousands",
  thousand: "thousands",
  m: "millions",
  M: "millions",
  million: "millions",
  bn: "billions",
  billion: "billions",
};

function measureOf(currency: string | undefined, unit: string | undefined): Measure | null {
  if (unit === undefined) return null;
  if (unit === "%" || /^per ?cent$|^percentage points?$|^points?$|^pp$/u.test(unit))
    return "percents and points";
  const scale = SCALES[unit];
  return scale === undefined || currency === undefined ? null : `money in ${scale}`;
}

/** What a picture's line says is cut off its image, in parts of a hundred: no figure of the deck's. */
const CROPPED = / · crop(?:ped)? [^·]*/gu;

/** Each figure of a text with its measure, or none, and its decimal places. */
function figuresIn(text: string): Figure[] {
  return [...text.replace(CROPPED, "").matchAll(FIGURE)].map((m) => ({
    text: m[0].trim(),
    measure: measureOf(m[1], m[4]),
    places: m[3]?.length ?? 0,
  }));
}

/** A slide file's texts by what they belong to: a cell or paragraph by its anchor, a chart's series by its name. */
function keyed(file: string): Map<string, string> {
  const out = new Map<string, string>();
  let piece = "";
  for (const raw of file.split("\n")) {
    const line = raw.trim();
    const head = /^\{([a-z0-9]+)\} .*? · x [\d.-]+ y /u.exec(line);
    if (head !== null) piece = head[1] ?? "";
    if (line.startsWith("| ")) {
      for (const m of line.matchAll(/\{([a-z0-9]+)\} ((?:[^|\\]|\\.)*?) \|/gu))
        out.set(`cell ${m[1] ?? ""}`, m[2] ?? "");
      continue;
    }
    const series = /^series "((?:[^"\\]|\\.)*)": (.*)$/u.exec(line);
    if (series !== null) out.set(`${piece} series ${series[1] ?? ""}`, series[2] ?? "");
    const own = /^\{([a-z0-9]+)\} (.*)$/u.exec(line);
    if (own !== null) out.set(own[1] ?? "", own[2] ?? "");
  }
  return out;
}

const placesText = (n: number): string =>
  n === 0 ? "none" : `${n} decimal place${n === 1 ? "" : "s"}`;

/**
 * The receipt's lines: each figure the save wrote on a touched slide finer than the one it replaced, or than the
 * deck's for its measure. `touched` holds each touched slide's file name with its text after the save; `before`,
 * every folder file's text before it, by name.
 */
export function finerFigures(
  touched: readonly { readonly at: string; readonly text: string }[],
  before: Readonly<Record<string, string>>,
): string[] {
  const deck = new Map<Measure, number>();
  // The slides' own files: the folder's guide gives formats such as 0.0% as examples, not as the deck's.
  const slides = Object.entries(before).filter(([path]) => path.startsWith("slides/"));
  for (const [, t] of slides)
    for (const f of figuresIn(t))
      if (f.measure !== null) deck.set(f.measure, Math.max(deck.get(f.measure) ?? 0, f.places));
  const out = new Set<string>();
  for (const s of touched) {
    const was = keyed(before[s.at] ?? "");
    const lines = new Set((before[s.at] ?? "").split("\n").map((l) => l.trim()));
    for (const [key, text] of keyed(s.text)) {
      const old = was.get(key);
      if (old === text || lines.has(text)) continue;
      const olds = figuresIn(old ?? "");
      const chart = key.includes(" series ");
      // A series writes its points as finely as its finest one did: a point given as many places is no finer.
      const series = chart ? Math.max(0, ...olds.map((o) => o.places)) : 0;
      for (const [i, f] of figuresIn(text).entries()) {
        const same = olds.filter((o) => o.measure === f.measure);
        const k = figuresIn(text)
          .slice(0, i)
          .filter((x) => x.measure === f.measure).length;
        const replaced = chart ? olds[i] : f.measure === null ? undefined : same[k];
        const usual = f.measure === null ? undefined : deck.get(f.measure);
        if (replaced !== undefined && f.places > replaced.places && f.places > series)
          out.add(
            `${s.at}: "${f.text}" replaces "${replaced.text}", with ${placesText(f.places)} where it had ${placesText(replaced.places)}`,
          );
        else if (replaced === undefined && usual !== undefined && f.places > usual)
          out.add(
            `${s.at}: "${f.text}" has ${placesText(f.places)} where the deck writes ${f.measure ?? ""} with ${placesText(usual)}`,
          );
      }
    }
  }
  return [...out];
}

/** The receipt's heading over those lines: the request may give such a figure, so it says to check, not to round. */
export const FINER =
  "Figures this save wrote finer than the deck writes them, each to check against the request:";
