// A field that begins and never ends, as a contents list is left whose last line was deleted with the end mark in it. By
// the format (ECMA-376 Part 1, 17.16.18) it is no field then, and what it shows is words like any other.
import { cut, type Finding } from "./things.ts";
import { unendedIn, type Field } from "./word-fields.ts";
import type { WordRead } from "./word-read.ts";

const END = '<w:r><w:fldChar w:fldCharType="end"/></w:r>';

const unended = (r: WordRead): Field[] => r.view.wdoc.stories.flatMap((s) => unendedIn(s.named));

/** `was`: null where no old file is known. */
export function unendedFindings(was: WordRead | null, now: WordRead): Finding[] {
  const had = new Set((was === null ? [] : unended(was)).map((f) => f.instr));
  return unended(now).flatMap((f): Finding[] => {
    if (had.has(f.instr)) return [];
    const list = f.name === "TOC";
    return [{
      key: `field unended ${f.instr}`,
      at: list ? "the contents field" : `the field ${cut(f.instr)}`,
      seen: `it begins and has no end mark, so that the file format takes it for no field, and ${list ? "its lines" : "what it shows"} for typed words`,
      fix: `Put ${END} ${list ? "at the end of its last line" : "after what it shows"}`,
      rank: 1,
    }];
  });
}
