// deck.md and theme.md of a deck's folder. deck.md: the deck's facts and how long its notes are, its slide size, the
// file's title, author and language, and its footer and slide numbers (the lines a save reads), and the slides in order
// under their sections. theme.md: each theme's fonts and colours (its colours line a save reads), the looks the deck's
// pieces share, and each layout with its placeholders.
import type { DeckHeader, DeckProjection } from "@agentic-office/contracts";
import { EMPTY_POINT } from "./chart-number.ts";
import type { ChartTable } from "./chart-rows.ts";
import { footLines } from "./foot.ts";
import { lookLines } from "./look-line.ts";
import { notesSaid } from "./notes-length.ts";
import { cellText, flagCount, HIDES_MASTER, oneLine, slidePath, type FolderDeck } from "./render.ts";
import { widthsSaid } from "./runs.ts";

const plural = (n: number, one: string): string => `${n} ${one}${n === 1 ? "" : "s"}`;

/** The three properties deck.md shows and a save reads, in this order, after the slide size. */
export const PROPS = ["title", "author", "language"] as const;
/** The key of deck.md's slide size line, `slide size: 13.33 × 7.50 in (16:9)`, which a save reads too. */
export const SIZE_KEY = "slide size";
const SIZE =
  /^(\d+(?:\.\d+)?)\s*(?:×|x|by)\s*(\d+(?:\.\d+)?)\s*(?:in|inches|")?\s*(?:\([^()]*\))?$/iu;

/** A slide size line's value in inches, width then height: "13.33 × 7.50 in (16:9)"; null for any other text. */
export function sizeOf(value: string): { readonly w: number; readonly h: number } | null {
  const m = SIZE.exec(value.trim());
  return m === null ? null : { w: Number(m[1]), h: Number(m[2]) };
}

function hiddenLine(h: DeckHeader["hidden"][number]): string {
  const where = h.slide === null ? "" : ` on slide ${h.slide}`;
  const what = h.kind.replaceAll("_", " ");
  return `- ${what}${where}${h.anchor === null ? "" : ` {${h.anchor}}`}${h.detail === null ? "" : `: ${oneLine(h.detail)}`}`;
}

export function deckText(x: FolderDeck): string {
  const h = x.header;
  const props = h.properties ?? { title: null, author: null, language: null };
  const of = x.slides.length;
  const lines: string[] = [
    `# ${h.doc}`,
    `${plural(of, "slide")} · ${notesSaid(x.slides.map((s) => ({ slide: s.number, text: s.notes.paragraphs.map((p) => p.text).join("\n") })))}`,
    "",
    "The file's properties (a save writes a change to these six lines; the footer and the slide numbers, `on`, `off` or `on, title slides too`, go on every slide but a title slide, through the deck's own places):",
    `${SIZE_KEY}: ${h.size}`,
    ...PROPS.map((k) => `${k}: ${oneLine(props[k] ?? "")}`),
    ...footLines(x),
    ...lookLines(h.look, of),
    "",
    "The slides in order, each a file in slides/ (read only here):",
  ];
  let section: string | null = null;
  for (const s of x.slides) {
    if (s.section !== null && s.section !== section) lines.push(`## section "${oneLine(s.section)}"`);
    section = s.section;
    const line = x.lines.find((l) => l.anchor === s.anchor);
    const title = line?.title ?? null;
    const n = flagCount(s);
    const flags = n > 0 ? ` · ${n} ⚑` : "";
    lines.push(
      `${slidePath(s, of)} · ${s.layout}${s.hidden ? " · hidden" : ""} · ${title === null ? "(no title)" : oneLine(title)}${flags}`,
    );
  }
  if (h.hidden.length > 0) lines.push("", "Hidden in the file:", ...h.hidden.map(hiddenLine));
  if (h.kept.length > 0) lines.push("", `Kept as they are: ${h.kept.join(", ")}.`);
  return `${lines.join("\n")}\n`;
}

/** A face as a read names it, with what draws it here when that is not the face itself. */
const face = (f: DeckHeader["themes"][number]["heading"]): string =>
  f.status === "exact" || f.status === "embedded" || f.drawnWith === f.name
    ? f.name
    : `${f.name} (drawn here with ${f.drawnWith}, ${widthsSaid(f.status, f.drawnWith)})`;

/**
 * What a slide of a deck made from nothing may hold, ready to change: the forms as a new slide's lines, which say more
 * of how a slide is to look than their rule does.
 */
const FORMS = `Content in the form it has, as a new slide's lines (write your words in place of these; no two slides in a row in one form):
parts, reasons, options, what is asked:
content: pieces · row
  - icon: clock
    heading: Late by days
    text: A gap shows only when the sheets are typed
  - icon: users
    heading: Two crews
    text: Each keeps its own list
dates:
content: pieces · timeline
  - heading: 4 May 2027
    text: Order signed
  - heading: 1 July 2027
    text: First week in use
one figure and what explains it:
content: pieces · row
  - stat: 71%
    text: of repairs done in a week
    chip: Target 60%
    tone: dark
pieces · column · beside
  - icon: wrench
    heading: One more fitter
    text: Since March
  - icon: truck
    heading: Parts on site
    text: No wait for the van
figures to compare:
content: chart column
  categories: 2025 · 2026 · 2027
  series "Repairs": 210 · 260 · 340
  alt: Repairs rose from 210 in 2025 to 340 in 2027`;

/** ` · no bullets in its content`: the places of a layout whose words the deck draws with none. */
const unbulleted = (places: readonly string[] = []): string =>
  places.length === 0 ? "" : ` · no bullets in its ${places.join(", ")}`;

/** The theme's fonts for East Asian letters after its others, where it names one. */
const eastAsian = (f: { readonly heading?: string; readonly body?: string } = {}): string =>
  [["heading", f.heading] as const, ["body", f.body] as const]
    .flatMap(([k, name]) => (name === undefined ? [] : [` · East Asian ${k} font ${name}`]))
    .join("");

export function themeText(x: FolderDeck): string {
  const h = x.header;
  const lines: string[] = [
    "# The deck's look (a save writes a change to a theme's colours line; the rest is read only)",
  ];
  for (const t of h.themes) {
    const master =
      h.themes.length > 1 ? ` (master "${t.master}", ${plural(t.slides, "slide")})` : "";
    lines.push(
      "",
      `theme "${t.name}"${master}: heading font ${face(t.heading)} · body font ${face(t.body)}${eastAsian(t.eastAsia)}`,
      `colours: ${t.colors.map((c) => `${c.slot} ${c.rgb}`).join(" · ")}`,
    );
  }
  for (const c of x.alone ?? [])
    lines.push(`used once: ${c.rgb}, on slide ${c.slide}; no other colour of the deck is near it`);
  if (h.classes.length > 0)
    lines.push(
      "",
      "The looks the deck's pieces share (a new piece takes its kind's):",
      ...h.classes.map(
        (c) => `- ${c.id}: ${c.label} · ${c.source}${c.reach === "" ? "" : ` · ${c.reach}`}`,
      ),
    );
  lines.push(
    "",
    "Layouts, each with the placeholders a slide's lines name (a new slide or a changed layout names one):",
    ...h.layouts.map(
      (l) =>
        `- "${l.name}": ${l.placeholders.length === 0 ? "no placeholders" : l.placeholders.join(", ")}${x.slides.length === 0 ? "" : ` · ${l.slides === 0 ? "no slide uses it" : plural(l.slides, "slide")}`}${l.use === undefined ? "" : ` · ${l.use}`}${unbulleted(x.plain?.[l.name])}${x.hiding?.includes(l.name) === true ? ` · ${HIDES_MASTER}` : ""}`,
    ),
  );
  if (h.otherLayouts > 0) lines.push(`- and ${plural(h.otherLayouts, "other layout")}`);
  if (x.slides.length === 1 && h.layouts.some((l) => l.use !== undefined)) lines.push("", FORMS);
  return `${lines.join("\n")}\n`;
}

const rowText = (cells: readonly string[]): string => `| ${cells.map(cellText).join(" | ")} |`;

/** A long chart's points, charts/<its anchor>.md (chart-rows.ts). */
export const rowsText = (anchor: string, slide: number, t: ChartTable): string =>
  [
    `# {${anchor}}, the chart on slide ${slide}: a row for each category, a column for each series; change, add or delete either`,
    rowText(["", ...t.series.map((s) => s.name)]),
    ...t.categories.map((c, i) => rowText([c, ...t.series.map((s) => s.values[i] || EMPTY_POINT)])),
    "",
  ].join("\n");
