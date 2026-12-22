// Words put on a PDF's page in the place of others that do not look like them, as a script leaves them that takes a
// word out and writes the new one in the first font at hand: another face, size, weight or colour amid a line that is
// all of one look, or off its baseline. Another face alone is named only where the machine holds the right one.
import { cut, facesApart, familiesOf, pageName, putIn, some, type Finding, type PutIn, type WordLook } from "@agentic-office/service/ao/check";
import { machineFonts, type DiskFonts } from "../pdf/machine-fonts.ts";
import type { PdfLook } from "./parts.ts";

/** Letters this much smaller or larger than those they replace are seen to be. */
const SIZES = { least: 0.88, most: 1.14 };
/** A baseline this far off, in points or in sizes, is seen to be. */
const OFF = { points: 1, sizes: 0.1 };
/** A colour with no part over this, of 255, is black to the eye. */
const DARK = 80;

const points = (n: number): string => `${Math.round(n * 10) / 10} pt`;
const black = (colour: string): boolean => [1, 3, 5].every((k) => Number.parseInt(colour.slice(k, k + 2), 16) <= DARK);
/** A font's name as a person says it: "TimesNewRomanPS-BoldMT" is Times New Roman. */
const said = (font: string): string =>
  font.replace(/(?:PS)?(?:-(?:Bold|Italic|Oblique|Regular|Roman)+)?(?:MT)?$/u, "").replace(/([a-z])([A-Z])/gu, "$1 $2").replace(/[-,_]+/gu, " ").trim();

/** The file of the machine that holds the face a word was in; null for none. */
const fileOf = (fonts: DiskFonts, { was, text }: PutIn): string | null =>
  fonts.path({ families: familiesOf(was.font), style: { bold: was.bold, italic: was.italic, serif: false, fixed: false }, text: text.replaceAll(" ", "") });

/** How new words differ from those they replaced, as the eye sees it. */
function differences({ was, now, amid }: PutIn, file: string | null): string[] {
  const [ratio, down] = [now.size / was.size, now.base - was.base];
  return [
    ...(file !== null && facesApart(was.font, now.font) ? [`in ${said(now.font)}, not ${said(was.font)}`] : []),
    ...(ratio < SIZES.least || ratio > SIZES.most ? [`${points(now.size)}, not ${points(was.size)}`] : []),
    ...(was.bold === now.bold ? [] : [was.bold ? "not bold" : "bold"]),
    ...(was.italic === now.italic ? [] : [was.italic ? "not italic" : "italic"]),
    ...(now.colour === "#000000" && !black(was.colour) ? [`black, not ${was.colour}`] : []),
    ...(amid && Math.abs(down) > Math.max(OFF.points, OFF.sizes * was.size) ? [`${points(Math.abs(down))} ${down > 0 ? "lower" : "higher"}`] : []),
  ];
}

const lookSaid = (w: WordLook, file: string | null): string =>
  `${said(w.font)}${w.bold ? " bold" : ""}${w.italic ? " italic" : ""} ${points(w.size)}${file === null ? "" : ` (${file})`}${black(w.colour) ? "" : `, ${w.colour}`}`;

export function otherFace({ was, now, env }: PdfLook): Finding[] {
  const put = was === null ? [] : putIn(was, now);
  if (put.length === 0) return [];
  const fonts = machineFonts(null, env);
  const odd = put.flatMap((p) => {
    const file = fileOf(fonts, p);
    const how = differences(p, file).join("; ");
    return how === "" ? [] : [{ p, file, how }];
  });
  return [...Map.groupBy(odd, (o) => `${o.how} ${o.p.was.font}`).values()].flatMap((all): Finding[] => {
    const [first] = all;
    if (first === undefined) return [];
    const pages = [...new Set(all.map((o) => pageName(now.model, o.p.page)))];
    const [does, it, took] = all.length === 1 ? ["does", "it", "it took"] : ["do", "them", "they took"];
    return [
      {
        key: `other face ${all.map((o) => `${pageName(now.model, o.p.page)} ${o.p.text}`).join("|")}`,
        at: pages.length === 1 ? (pages[0] ?? "the file") : "the file",
        seen: `${some(all.map((o) => `"${cut(o.p.text, 32)}"`))} ${does} not look like the words ${took} the place of: ${first.how}`,
        fix: `Set ${it} as those were, in ${lookSaid(first.p.was, first.file)}, on the same baseline`,
        rank: 2,
      },
    ];
  });
}
