// A header or footer line whose right tab stop is not at the right edge of a section's text, said by the save that
// leaves it so and by ao look: where the stop stands, how wide that section's text is, and the line to write. One stop
// set for a portrait page leaves a page number in mid-page on the landscape section that shows the same footer. A save
// and a look name only those the session made so: a file's own is as its author set it.
import { existsSync, readFileSync } from "node:fs";
import { join } from "node:path";
import {
  DEFAULT_LIMITS,
  offStops,
  openPackage,
  readDocument,
  type OffStop,
} from "@agentic-office/service/core";
import { bodyTexts } from "./page-lines.ts";

function offIn(bytes: Uint8Array | null): OffStop[] {
  const opened = bytes === null ? null : openPackage(bytes, DEFAULT_LIMITS);
  return opened === null || !opened.ok ? [] : offStops(readDocument(opened.doc));
}

const keyOf = (s: OffStop): string => `${s.which}/${s.pages}/${s.line}/${s.stop}/${s.text}`;

const TAGGED = /^\{[0-9a-z]{6}\} \[sections? ([\d, ]+) · ([^\]·]+?)(?: · ([^\]]*))?\]/u;
const KIND: Readonly<Record<string, string>> = { first: "first-page ", even: "even-page " };
const kindOf = (s: OffStop): string => `${KIND[s.pages] ?? ""}${s.which}`;

/** The number of header-footer.md's line that shows the stop's, and whether its [ ] holds tab stops; else null. */
function lineOf(folder: string, s: OffStop): { readonly at: number; readonly tabs: boolean } | null {
  const path = join(folder, "header-footer.md");
  if (!existsSync(path)) return null;
  const lines = readFileSync(path, "utf8")
    .split("\n")
    .flatMap((l, k) => {
      const [, sections = "", kinds = "", look = ""] = TAGGED.exec(l) ?? [];
      const shows =
        sections.split(", ").map(Number).includes(s.section) &&
        kinds.split(", ").includes(kindOf(s));
      return shows ? [{ at: k + 1, tabs: /(?:^| · )tabs /u.test(look) }] : [];
    });
  return lines.length === s.lines ? (lines[s.line] ?? null) : null;
}

/** The words on a section's line in body.md that link its header or footer, and those that give it its own. */
function linkOf(folder: string, s: OffStop): { readonly was: string; readonly own: string } {
  const lines = bodyTexts(folder)
    .flatMap((t) => t.split("\n"))
    .filter((l) => /⟦(?:section break|end of the document)/u.test(l));
  const both = "header and footer as the section before";
  const other = s.which === "footer" ? "header" : "footer";
  return lines[s.section - 1]?.includes(both) === true
    ? { was: both, own: `own ${s.which} · ${other} as the section before` }
    : { was: `${s.which} as the section before`, own: `own ${s.which}` };
}

function noteOf(folder: string, s: OffStop): string {
  const l = lineOf(folder, s);
  const gap = Math.round((s.text - s.stop) * 10) / 10;
  const name = `${l === null ? "" : `header-footer.md line ${l.at}: `}the ${kindOf(s)}`;
  const said = `${name} has its right tab stop at ${s.stop} pt, and section ${s.section}'s text is ${s.text} pt wide, so its last words stand ${Math.abs(gap)} pt ${gap > 0 ? "short of" : "past"} the right edge there`;
  const stops = s.fit.map((t) => `${t.pos} pt${t.align === "left" ? "" : ` ${t.align}`}`);
  const set = `[tabs ${stops.join(", ")}]${l?.tabs === true ? " in place of its tabs" : ""}`;
  if (!s.linked)
    return s.fitsElsewhere
      ? `${said}: write ${set} on that line, once the section after it, which shows it too, has own ${s.which} on its line in body.md.`
      : `${said}: write ${set} on that line.`;
  const { was, own } = linkOf(folder, s);
  return `${said}: write ${own} in place of ${was} on section ${s.section}'s line in body.md and save, then ${set} on the line header-footer.md shows for section ${s.section}.`;
}

/** The notes on the lines the document came to hold so from `was` to `now`; none known before for null. */
export function offStopNotes(was: Uint8Array | null, now: Uint8Array, folder: string): string[] {
  const off = offIn(now);
  if (off.length === 0) return [];
  const had = new Set(offIn(was).map(keyOf));
  return off.filter((s) => !had.has(keyOf(s))).map((s) => noteOf(folder, s));
}
