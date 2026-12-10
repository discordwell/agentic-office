// A stamp item of pdf.annotate as its op: its pages as keys, its size, and its text checked against what a stamp can
// draw. A file that declares PDF/A refuses it, since its font is not embedded; the rights gate is resolveNotes's. An
// unstamp names a stamp the turn's base holds.
import {
  endingNumber,
  STAMP_SIZE,
  stampTexts,
  type PdfStampInput,
  type RefusalReason,
} from "@agentic-office/contracts";
import { parsePages, type PageKey, type PdfOp } from "@agentic-office/types";
import type { PdfModel } from "../read/index.ts";
import { unprintable } from "../notes/printed.ts";

const issue = (i: number, key: string, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path: `items[${i}].${key}`, problem, expected, didYouMean: null }],
});

/** The page keys `pages` names: "all", or a list as "1,4,7-9". */
function pagesOf(
  model: PdfModel,
  pages: string,
  i: number,
  key: string,
): PageKey[] | RefusalReason {
  const count = model.pages.length;
  if (pages.trim().toLowerCase() === "all") return model.pages.map((p) => p.key);
  const parsed = parsePages(pages, count);
  if (!parsed.ok)
    return issue(
      i,
      `${key}.pages`,
      `"${pages}" names no pages of the file`,
      `"all", or pages from 1 to ${count} as "1,4,7-9"`,
    );
  const numbers = parsed.spans.flatMap((s) =>
    Array.from({ length: s.last - s.first + 1 }, (_, k) => s.first + k),
  );
  return [...new Set(numbers)].sort((a, b) => a - b).flatMap((n) => model.pages[n - 1]?.key ?? []);
}

/** Why a text cannot be a stamp's, or null. */
function unfit(model: PdfModel, s: PdfStampInput, i: number, key: string): RefusalReason | null {
  if (model.meta.pdfa !== null)
    return issue(
      i,
      key,
      `cannot be used: the file declares PDF/A-${model.meta.pdfa}, which requires every font in it embedded, and a stamp's font is not`,
      "a printed note, or no stamp",
    );
  const missing = unprintable(s.text);
  if (missing.length > 0)
    return issue(
      i,
      `${key}.text`,
      `holds ${missing.map((c) => `"${c}"`).join(", ")}, which a stamp's font cannot draw`,
      "the text without those characters",
    );
  if (/[\r\n]/u.test(s.text))
    return issue(i, `${key}.text`, "holds a line break", "one line of text");
  if (s.numbered === true && endingNumber(s.text) === null)
    return issue(
      i,
      `${key}.text`,
      "is numbered but does not end with a number",
      'the first page\'s text ending with its number, as "ABC-000101"',
    );
  return null;
}

/** The op of a stamp or unstamp item; `base` is the turn's base, whose stamps alone an unstamp takes out. */
export function stampOp(
  model: PdfModel,
  base: PdfModel,
  item: { readonly stamp?: PdfStampInput; readonly unstamp?: PdfStampInput },
  i: number,
): PdfOp | RefusalReason {
  const key = item.stamp !== undefined ? "stamp" : "unstamp";
  const s = item.stamp ?? item.unstamp;
  if (s === undefined) return issue(i, key, "is missing", "a stamp");
  const pages = pagesOf(model, s.pages, i, key);
  if (!Array.isArray(pages)) return pages;
  const bad = key === "stamp" ? unfit(model, s, i, key) : null;
  if (bad !== null) return bad;
  const stamp = {
    pages,
    at: s.at,
    text: s.text,
    numbered: s.numbered ?? false,
    size: s.size ?? STAMP_SIZE,
  };
  if (key === "stamp") return { op: "stamp", stamp };
  const texts = stampTexts(s.text, stamp.numbered, pages.length);
  for (const [k, p] of pages.entries()) {
    const page = base.pages.find((x) => x.key === p);
    const hit = page?.stamps.find((x) => x.at === s.at && x.text === texts[k]);
    const n = base.pages.findIndex((x) => x.key === p) + 1;
    if (hit === undefined)
      return issue(
        i,
        "unstamp",
        `names "${texts[k] ?? ""}" at the ${s.at} of page ${n}, and the page has no such stamp`,
        "a stamp the file has, as a read lists it",
      );
    if (hit.in === null)
      return issue(
        i,
        "unstamp",
        `names a stamp on page ${n} that the page draws across two of its content streams, which ao does not cut`,
        "leave it",
      );
  }
  return { op: "unstamp", stamp };
}
