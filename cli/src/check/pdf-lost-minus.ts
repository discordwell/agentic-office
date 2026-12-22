// A sum put on a PDF's page whose sign its font did not have, as PyMuPDF prints "16 · 6 = 10" where 16 − 6 was meant:
// a dot or a question mark between two figures that do not come to the third with it, and do with the sign.
import { cut, listed, pageName, type Finding } from "@agentic-office/service/ao/check";
import type { PdfLook } from "./parts.ts";

const FIGURE = String.raw`\d(?:[\d,]*\d)?(?:\.\d+)?`;
const SUM = new RegExp(String.raw`(?<![\d.,])(?<a>${FIGURE})\s?(?<sign>[·•?\u{fffd}□])\s?(?<b>${FIGURE})\s?=\s?[£$€]?(?<c>${FIGURE})(?![\d,]*\.?\d)`, "gu");
const SIGNS: readonly (readonly [string, (a: number, b: number) => number])[] = [
  ["−", (a, b) => a - b],
  ["×", (a, b) => a * b],
  ["÷", (a, b) => a / b],
];

interface Lost {
  readonly sum: string;
  readonly shown: string;
  readonly meant: string;
}

/** The sums of a line that hold with another sign than the one shown; a dot that multiplies is one. */
function lostIn(text: string): Lost[] {
  return [...text.matchAll(SUM)].flatMap((m): Lost[] => {
    const { a = "", b = "", c = "", sign = "" } = m.groups ?? {};
    const [x, y, z] = [a, b, c].map((n) => Number(n.replaceAll(",", ""))) as [number, number, number];
    const [meant] = SIGNS.find(([, does]) => Math.abs(does(x, y) - z) < 0.005) ?? [];
    return meant === undefined || (sign !== "?" && meant === "×") ? [] : [{ sum: m[0], shown: sign, meant }];
  });
}

export function lostMinus({ was, now }: PdfLook): Finding[] {
  const linesOf = ({ model }: PdfLook["now"]) => model.pages.flatMap((page) => page.lines.map((l) => ({ page, text: l.spans.map((s) => s.text).join("") })));
  const had = new Set(was === null ? [] : linesOf(was).map((l) => l.text));
  const lost = linesOf(now).filter((l) => !had.has(l.text)).flatMap(({ page, text }) => lostIn(text).map((l) => ({ ...l, page })));
  const [first] = lost;
  if (first === undefined) return [];
  const sums = lost.map((l) => `"${cut(l.sum, 40)}"${lost.length === 1 ? "" : ` on ${pageName(now.model, l.page)}`}`);
  return [
    {
      key: `lost signs ${lost.map((l) => l.sum).join("|")}`,
      at: lost.length === 1 ? pageName(now.model, first.page) : "the file",
      seen: `${listed(sums)} ${lost.length === 1 ? "shows" : "show"} "${first.shown}" where "${first.meant}" is meant: the font has no such sign`,
      fix: `Write "${first.meant === "−" ? "-" : first.meant === "×" ? "x" : "/"}" there, or set the words in a font that has the sign, and look for other signs of yours lost so`,
      rank: 1,
    },
  ];
}
