// Words put on a PDF's page in the place of others that do not look like them, as a script leaves them that takes a
// word out and writes the new one in the first font at hand: another face, size, weight or colour amid a line that is
// all of one look, or off its baseline. Another face alone is named only where the machine holds the right one, and a
// line that says its own words again in another size alone is not named: it was set anew for its size.
import { cut, facesApart, familiesOf, listed, pageName, putIn, some, type Finding, type PdfRead, type PutIn, type WordLook } from "@agentic-office/service/ao/check";
import { machineFonts, type DiskFonts } from "../pdf/machine-fonts.ts";
import type { PdfLook } from "./parts.ts";

/** Letters this much smaller or larger than those they replace are seen to be. */
const SIZES = { least: 0.88, most: 1.14 };
/** A baseline this far off, in points or in sizes, is seen to be. */
const OFF = { points: 1, sizes: 0.1 };
/** A colour with no part over this, of 255, is black to the eye. */
const DARK = 80;
/** At most so many looks are named. */
const NAMED = 4;

const points = (n: number): string => `${Math.round(n * 10) / 10} pt`;
const black = (colour: string): boolean => [1, 3, 5].every((k) => Number.parseInt(colour.slice(k, k + 2), 16) <= DARK);
/** A font's name without the letters that mark a subset of it. The weight of one font is reckoned otherwise after another program wrote it. */
const whole = (font: string): string => font.replace(/^[A-Z]{6}\+/u, "");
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
    ...(was.bold === now.bold || whole(was.font) === whole(now.font) ? [] : [was.bold ? "not bold" : "bold"]),
    ...(was.italic === now.italic ? [] : [was.italic ? "not italic" : "italic"]),
    ...(now.colour === "#000000" && !black(was.colour) ? [`black, not ${was.colour}`] : []),
    ...(amid && Math.abs(down) > Math.max(OFF.points, OFF.sizes * was.size) ? [`${points(Math.abs(down))} ${down > 0 ? "lower" : "higher"}`] : []),
  ];
}

/** What a person has done to words that stay as they are: bold or slanted letters to stress them. */
const STRESS: ReadonlySet<string> = new Set(["bold", "italic"]);
/** Whether the same words were only stressed, or made black as all that had their colour. */
const isMeant = ({ was, again }: PutIn, how: readonly string[], colours: ReadonlySet<string>): boolean =>
  how.every((h) => again && (STRESS.has(h) || (h.startsWith("black, not ") && !colours.has(was.colour))));

/** Whether a whole line was only made larger or smaller. */
const isResized = ({ was, now, amid, again }: PutIn): boolean =>
  again && !amid && whole(was.font) === whole(now.font) && was.bold === now.bold && was.italic === now.italic && was.colour === now.colour;

const lookSaid = (w: WordLook, file: string | null): string =>
  `${said(w.font)}${w.bold ? " bold" : ""}${w.italic ? " italic" : ""} ${points(w.size)}${file === null ? "" : ` (${file})`}${black(w.colour) ? "" : `, ${w.colour}`}`;

interface Odd {
  readonly p: PutIn;
  readonly how: string;
  /** The look of the words it replaced, as the cure names it. */
  readonly look: string;
}
const countOf = (all: readonly Odd[], o: Odd): number => all.filter((x) => x.look === o.look && x.how === o.how).length;

/** All of them in one line, as one script leaves them: how the first of the most frequent kind differs, and each look that was there. */
function oneOf(odd: readonly Odd[], model: PdfRead["model"]): Finding {
  const [first] = odd as [Odd];
  const pages = [...new Set(odd.map((o) => pageName(model, o.p.page)))];
  const at = pages.length === 1 ? (pages[0] ?? "the file") : "the file";
  const texts = [...new Set(odd.map((o) => o.p.text))];
  const [one, alike] = [odd.length === 1, odd.every((o) => o.how === first.how)];
  const names = texts.length === 1 && !one ? `"${cut(first.p.text, 32)}" in ${odd.length} places` : some(texts.map((t) => `"${cut(t, 32)}"`));
  const single = texts.length === 1;
  const looks = [...new Set(odd.map((o) => o.look))];
  const more = looks.length - NAMED;
  const each = [...looks.slice(0, NAMED), ...(more > 0 ? [`${more} more looks`] : [])];
  return {
    key: `other face ${odd.map((o) => `${pageName(model, o.p.page)} ${o.p.text}`).join("|")}`,
    at,
    seen: `${names} ${single ? "does" : "do"} not look like the words ${single ? "it" : "they"} took the place of: ${alike ? "" : `${single ? "one" : `"${cut(first.p.text, 32)}"`} on ${pageName(model, first.p.page)} is `}${first.how}`,
    fix: looks.length === 1 ? `Set ${single ? "it" : "them"} as those were, in ${each.join("")}, on the same baseline` : `Set each on the baseline and in the look of what stood there: ${listed(each)}`,
    rank: 2,
  };
}

export function otherFace({ was, now, env }: PdfLook): Finding[] {
  const put = was === null ? [] : putIn(was, now).filter((p) => !isResized(p));
  if (put.length === 0) return [];
  const fonts = machineFonts(null, env);
  const colours = new Set(now.model.pages.flatMap((p) => p.lines.flatMap((l) => l.spans.map((s) => s.color))));
  const odd = put.flatMap((p) => {
    const file = fileOf(fonts, p);
    const how = differences(p, file);
    return isMeant(p, how, colours) ? [] : [{ p, how: how.join("; "), look: lookSaid(p.was, file) }];
  });
  return odd.length === 0 ? [] : [oneOf(odd.toSorted((a, b) => countOf(odd, b) - countOf(odd, a)), now.model)];
}
