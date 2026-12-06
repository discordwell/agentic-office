// doc.render's `pages` and `anchors` read at the boundary: "3", "2-5" or "1,4", at most four pages, and at most four
// anchors, since each page asked is an image.
import { RENDER_IMAGES, type RefusalReason } from "@agentic-office/contracts";

const EXPECTED = `"3", "2-5" or "1,4": at most ${RENDER_IMAGES} pages`;

const invalid = (path: string, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path, problem, expected, didYouMean: null }],
});

/** The pages asked, in order, or null when none is; refused when the text is not a page list or asks too many. */
export function pagesAsked(
  spec: string | undefined,
  anchors: readonly string[],
):
  | { readonly ok: true; readonly value: readonly number[] | null }
  | { readonly ok: false; readonly reason: RefusalReason } {
  if (anchors.length > RENDER_IMAGES)
    return {
      ok: false,
      reason: invalid("anchors", `${anchors.length} anchors`, `at most ${RENDER_IMAGES}`),
    };
  if (spec === undefined) return { ok: true, value: null };
  const pages = new Set<number>();
  for (const part of spec.split(",")) {
    const m = /^\s*(\d+)\s*(?:[-–]\s*(\d+)\s*)?$/u.exec(part);
    const from = Number(m?.[1]);
    const to = m?.[2] === undefined ? from : Number(m[2]);
    if (m === null || from < 1 || to < from || to - from >= RENDER_IMAGES)
      return { ok: false, reason: invalid("pages", JSON.stringify(spec), EXPECTED) };
    for (let p = from; p <= to; p++) pages.add(p);
  }
  if (pages.size > RENDER_IMAGES)
    return {
      ok: false,
      reason: invalid("pages", `${pages.size} pages in ${JSON.stringify(spec)}`, EXPECTED),
    };
  return { ok: true, value: [...pages].sort((a, b) => a - b) };
}
