// Chinese, Japanese and Korean words of a Word file whose own typeface was set for Latin letters alone.
import type { FontRef } from "../../core/index.ts";
import { fontsSaid, unsetIn, type Unset } from "./fonts.ts";
import type { Finding } from "./things.ts";
import type { WordRead } from "./word-read.ts";
import { textsIn } from "./word-words.ts";

const face = (f: FontRef | undefined): string => (f !== undefined && "face" in f ? f.face : "");

const unset = (r: WordRead): Unset[] =>
  r.paras.flatMap((p) =>
    [...textsIn(p.para.pieces)].flatMap(({ text, props }) => unsetIn(text, face(props.fonts?.ascii), face(props.fonts?.eastAsia))),
  );

export const fontFindings = (was: WordRead | null, now: WordRead): Finding[] =>
  fontsSaid(was === null ? [] : unset(was), unset(now), {
    whole: "the text",
    own: "the document",
    fix: (font) => `Set the run's East Asian typeface too: w:eastAsia="${font}" in its w:rFonts`,
  });
