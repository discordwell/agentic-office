// Words of a PDF's page in nearly the colour of the band they stand on: a table's heading row that a script fills dark
// blue while its words stay black, as ReportLab leaves those of a paragraph in a cell, whose colour is its own style's.
// Words on black are a black box's to tell of, and colours that the file had on one another before are its owner's.
import { pageName, some, type Finding, type PdfRead } from "@agentic-office/service/ao/check";
import { contrast } from "@agentic-office/service/core/checks";
import type { PdfLook } from "./parts.ts";
import { quoted } from "./said-once.ts";

type Page = PdfRead["model"]["pages"][number];

const [WHITE, BLACK] = ["ffffff", "000000"];
/** The contrast to 1 under which dark words on a darker colour than paper, and any words on any colour, are hard to read. */
const HARD = { dark: 3, any: 1.6 };
/** A ground this near black is a black box's. */
const BOX = 1.2;

interface Dim {
  readonly ink: string;
  readonly on: string;
  readonly words: string;
}

const isDark = (rgb: string): boolean => contrast(rgb, WHITE) >= 3 && contrast(rgb, WHITE) > contrast(rgb, BLACK);
const isDim = (ink: string, on: string): boolean =>
  contrast(on, BLACK) >= BOX && contrast(ink, on) < (isDark(on) && contrast(ink, WHITE) > contrast(on, WHITE) ? HARD.dark : HARD.any);

function dimOn(page: Page): Dim[] {
  if (page.fills.length === 0) return [];
  return page.lines
    .filter((l) => !l.invisible && l.covered.length === 0)
    .flatMap((l) => l.spans)
    .flatMap((s): Dim[] => {
      if (!/[\p{L}\p{N}]/u.test(s.text)) return [];
      const [x, y] = [(s.rect.x0 + s.rect.x1) / 2, (s.rect.top + s.rect.bottom) / 2];
      // The one drawn last lies on top.
      const on = page.fills.findLast((f) => f.x0 <= x && f.x1 >= x && f.top <= y && f.bottom >= y);
      const isWithin = on !== undefined && on.x0 <= s.rect.x0 + 1 && on.x1 >= s.rect.x1 - 1;
      return isWithin && isDim(s.color.slice(1), on.color.slice(1)) ? [{ ink: s.color.slice(1), on: on.color.slice(1), words: s.text.trim() }] : [];
    });
}

const NAMES: Readonly<Record<string, string>> = { [WHITE]: "white", [BLACK]: "black" };
const colour = (rgb: string): string => NAMES[rgb] ?? `#${rgb}`;

export function dimWords({ was, now }: PdfLook): Finding[] {
  const had = new Set((was?.model.pages ?? []).flatMap((p) => dimOn(p).map((d) => `${d.ink} ${d.on}`)));
  return now.model.pages.flatMap((page) =>
    [...Map.groupBy(dimOn(page), (d) => `${d.ink} ${d.on}`)].flatMap(([key, all]): Finding[] => {
      const [first] = all;
      if (first === undefined || had.has(key)) return [];
      const dark = isDark(first.on);
      return [
        {
          ...{ key: `dim ${pageName(now.model, page)} ${key}`, at: pageName(now.model, page), rank: 2 },
          seen: `the words ${some([...new Set(all.map((d) => quoted(d.words)))])} are ${colour(first.ink)} on ${colour(first.on)}, too ${dark ? "dark" : "light"} to read well`,
          fix: dark ? `Set them white (${was === null ? "ReportLab: a Paragraph in a table's cell takes its colour from its own style, not from the table's TEXTCOLOR" : "PyMuPDF: `color=(1, 1, 1)`"})` : "Give them a darker colour, or a dark band behind them",
        },
      ];
    }),
  );
}
