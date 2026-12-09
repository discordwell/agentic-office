// deck.md and theme.md of a deck's folder. deck.md: the deck's facts, its slide size, the file's title, author and
// language, and its footer (the lines a save reads), and the slides in order under their sections. theme.md: each
// theme's fonts and colours (its colours line a save reads), the looks the deck's pieces share, and each layout with
// its placeholders.
import type { DeckHeader, DeckProjection } from "@agentic-office/contracts";
import { oneLine, slidePath } from "./render.ts";

const plural = (n: number, one: string): string => `${n} ${one}${n === 1 ? "" : "s"}`;

/** The three properties deck.md shows and a save reads, in this order, after the slide size. */
export const PROPS = ["title", "author", "language"] as const;
/** The key of deck.md's slide size line, `slide size: 13.33 × 7.50 in (16:9)`, which a save reads too. */
export const SIZE_KEY = "slide size";
/** The key of deck.md's last property line: the words of the footers the slides show and of a new slide's. */
export const FOOTER_KEY = "footer";

/** The footer most of the slides show; else the one a slide made from the layouts shows, or "". */
function footerOf(x: DeckProjection): string {
  const counts = new Map<string, number>();
  for (const s of x.slides)
    for (const p of s.pieces)
      if (p.file.placeholder?.type === "ftr") {
        const text = oneLine(p.units.flatMap((u) => u.paragraphs.map((q) => q.text)).join(" "));
        if (text !== "") counts.set(text, (counts.get(text) ?? 0) + 1);
      }
  return [...counts].sort((a, b) => b[1] - a[1])[0]?.[0] ?? oneLine(x.header.footer ?? "");
}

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

export function deckText(x: DeckProjection): string {
  const h = x.header;
  const props = h.properties ?? { title: null, author: null, language: null };
  const of = x.slides.length;
  const lines: string[] = [
    `# ${h.doc}`,
    `${plural(of, "slide")} · notes on ${plural(h.notes, "slide")}`,
    "",
    "The file's properties (a save writes a change to these five lines; the footer is the words of each footer a slide shows, and of a new slide's):",
    `${SIZE_KEY}: ${h.size}`,
    ...PROPS.map((k) => `${k}: ${oneLine(props[k] ?? "")}`),
    `${FOOTER_KEY}: ${footerOf(x)}`,
    "",
    "The slides in order, each a file in slides/ (read only here):",
  ];
  let section: string | null = null;
  for (const s of x.slides) {
    if (s.section !== null && s.section !== section) lines.push(`## section "${s.section}"`);
    section = s.section;
    const line = x.lines.find((l) => l.anchor === s.anchor);
    const title = line?.title ?? null;
    const flags = (line?.flags ?? 0) > 0 ? ` · ${line?.flags ?? 0} ⚑` : "";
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
    : `${f.name} (drawn here with ${f.drawnWith}${f.status === "same_widths" ? ", same widths" : ", other widths"})`;

export function themeText(x: DeckProjection): string {
  const h = x.header;
  const lines: string[] = [
    "# The deck's look (a save writes a change to a theme's colours line; the rest is read only)",
  ];
  for (const t of h.themes) {
    const master =
      h.themes.length > 1 ? ` (master "${t.master}", ${plural(t.slides, "slide")})` : "";
    lines.push(
      "",
      `theme "${t.name}"${master}: heading font ${face(t.heading)} · body font ${face(t.body)}`,
      `colours: ${t.colors.map((c) => `${c.slot} ${c.rgb}`).join(" · ")}`,
    );
  }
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
        `- "${l.name}": ${l.placeholders.length === 0 ? "no placeholders" : l.placeholders.join(", ")} · ${l.slides === 0 ? "no slide uses it" : `${plural(l.slides, "slide")}`}${l.use === undefined ? "" : ` · ${l.use}`}`,
    ),
  );
  if (h.otherLayouts > 0) lines.push(`- and ${plural(h.otherLayouts, "other layout")}`);
  return `${lines.join("\n")}\n`;
}
