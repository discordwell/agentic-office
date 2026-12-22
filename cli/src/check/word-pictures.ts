// A Word file's pictures that are drawn out of their own shape or run off the page, each with the size that mends it.
// One the old file drew so is its owner's.
import { cut, oddPictures, type Finding, type OddPicture } from "@agentic-office/service/ao/check";
import type { WordLook } from "./parts.ts";

const nameOf = ({ alt, after }: OddPicture): string =>
  alt !== "" ? `the picture "${cut(alt, 40)}"` : after === "" ? "a picture" : `the picture after "${cut(after, 40)}"`;

const by = (width: number, height: number): string => `${Math.round(width)} by ${Math.round(height)} pt`;

/** Its size with its own shape, inside the one it has. */
const mended = ({ width, height, pulled }: OddPicture): readonly [number, number] =>
  pulled === null ? [width, height] : pulled > 1 ? [width / pulled, height] : [width, height * pulled];

/** "1.5 times", "twice". */
const times = (n: number): string => (Math.abs(n - 2) < 0.05 ? "twice" : `${n.toFixed(1)} times`);

function finding(p: OddPicture): Finding {
  const [width, height] = mended(p);
  const shape = p.pulled === null ? "" : `is drawn ${times(p.pulled > 1 ? p.pulled : 1 / p.pulled)} as ${p.pulled > 1 ? "wide" : "high"} as its own shape`;
  if (p.page === null)
    return { key: `picture shape ${p.sign}`, at: nameOf(p), seen: `it ${shape}`, fix: `Make it ${by(width, height)}, which is its own shape`, rank: 2 };
  const fits = Math.min(1, p.page.text / width);
  return {
    key: `picture page ${p.sign}`,
    at: nameOf(p),
    seen: `it is ${Math.round(p.width)} pt wide on a page of ${Math.round(p.page.width)} pt, so it runs off the page${shape === "" ? "" : `, and it ${shape}`}`,
    fix: `Make it ${by(width * fits, height * fits)}, as wide as the page's text`,
    rank: 1,
  };
}

export function pictureFindings(at: WordLook): Finding[] {
  const keys = (all: readonly OddPicture[]): Set<string> => new Set(all.map((p) => finding(p).key));
  const had = at.was === null ? new Set<string>() : keys(oddPictures(at.was));
  return oddPictures(at.now).map(finding).filter((f) => !had.has(f.key));
}
