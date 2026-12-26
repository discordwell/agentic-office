// Pages of a Word file with nothing on them, as its own marks make them: a page break, no words, and a second page
// break, or empty lines and a paragraph that begins on a new page. They are empty in whatever face the file is set, also
// where its pages cannot be drawn here. What a section that begins on a new page does after a page break is not told.
import type { OpenDocument } from "@agentic-office/contracts";
import { sectionProps, setupOf, type Piece, type ViewBlock } from "../../core/index.ts";
import { cut, type Finding } from "./things.ts";
import { wordRead, type WordRead } from "./word-read.ts";

export interface EmptyPage {
  /** The words of the paragraph after it. */
  readonly before: string;
  /** Whether empty lines stand on it: the paragraph after it begins on a new page by itself. */
  readonly lines: boolean;
}

type Mark = "break" | "words" | "new page" | "end of section" | "empty";

const isBreak = (p: Piece): boolean => p.k === "object" && p.construct === "break.page" && p.label === "page break";
/** What a block of the text puts on its page, in order. */
export function marksOf({ body, source }: ViewBlock): Mark[] {
  if (source.k === "sect") return ["end of section"];
  if (source.k !== "p" || source.para.cell !== undefined || (body.k === "text" && body.cell !== null)) return ["words"];
  const { para, pieces } = source.para;
  const held = pieces.flatMap((p): Mark[] => (isBreak(p) ? ["break"] : p.k === "break" || (p.k === "text" && p.text.trim() === "") ? [] : ["words"]));
  return [...(para.pageBreak === true ? (["new page"] as const) : []), ...(held.length === 0 ? (["empty"] as const) : held)];
}

export function emptyBetween(doc: OpenDocument): EmptyPage[] {
  const blocks = wordRead(doc).view.stories.find((s) => s.scope === "body")?.blocks ?? [];
  const found: EmptyPage[] = [];
  /** Since the last page break nothing but so many empty lines; null where words stand after it. */
  let since: number | null = null;
  let open: { readonly lines: boolean }[] = [];
  for (const b of blocks)
    for (const mark of marksOf(b)) {
      if (mark === "break" || mark === "new page") {
        if (since !== null && (mark === "break" || since > 0)) open.push({ lines: mark === "new page" });
        since = mark === "break" ? 0 : null;
      } else if (mark === "empty") since = since === null ? null : since + 1;
      else {
        if (mark === "words" && open.length > 0) {
          const before = b.body.k === "text" ? cut(b.body.text) : "";
          found.push(...open.map((o) => ({ ...o, before })));
        }
        open = [];
        since = null;
      }
    }
  return found;
}

/** A section with nothing in it that makes a page all the same. */
interface EmptySection {
  readonly after: string;
  /** The words after it; null for the file's last section. */
  readonly before: string | null;
  readonly lies: boolean;
}

function emptySections(read: WordRead): EmptySection[] {
  const body = read.view.wdoc.stories.find((s) => s.scope === "body")?.named;
  if (body === undefined) return [];
  const setups = sectionProps(body).map((at) => setupOf(body, at));
  const found: (Omit<EmptySection, "before"> & { before: string | null })[] = [];
  let [k, holds, last] = [0, false, ""];
  const end = (): void => {
    const [own, next] = [setups[k], setups[k + 1]];
    if (k > 0 && !holds && last !== "" && own?.start === "nextPage" && (next === undefined || next.start === "nextPage")) found.push({ after: last, before: null, lies: own.width > own.height });
    k++;
    holds = false;
  };
  for (const b of read.view.stories.find((s) => s.scope === "body")?.blocks ?? []) {
    const marks = marksOf(b);
    if (marks.includes("words")) {
      const words = b.body.k === "text" ? cut(b.body.text) : "";
      if (words !== "") for (const f of found) f.before ??= words;
      if (words !== "") last = words;
      holds = true;
    }
    if (marks.includes("end of section")) end();
  }
  end();
  return found;
}

/** The pages with nothing on them since what a section held was taken out and its break was left. */
export function emptiedSections(was: WordRead, now: WordRead): Finding[] {
  const [had, has] = [emptySections(was), emptySections(now)];
  if (has.length <= had.length) return [];
  return has.filter((s) => !had.some((h) => h.after === s.after || (h.before !== null && h.before === s.before))).map((s) => ({
    key: `emptied section ${s.after}`,
    at: "the text",
    seen: `an empty${s.lies ? " landscape" : ""} page ${s.before === null ? `ends the file, after "${s.after}"` : `stands between "${s.after}" and "${s.before}"`}: the section that made it holds nothing any more, and its break is there still`,
    fix: s.before === null ? "Take the section out: put the w:sectPr of the section before it in place of the last one in w:body, and take out the paragraph that held it" : "Take out the paragraph whose w:pPr holds the w:sectPr of the empty section",
    rank: 1,
  }));
}
