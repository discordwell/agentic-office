// What a new section of a Word file took over from the one it was copied from, as python-docx's `add_section` copies all
// but the headers: a page number to start at, so that its pages count from 1 again, and a first page unlike the others,
// so that an annex opens with the cover's header, or with none. A file whose later sections did so before does it on
// purpose. And a first page of its own that the file lost when its sections were set anew.
import { attr, child, sectionProps, type Named } from "../../core/index.ts";
import { fieldsIn } from "./word-fields.ts";
import { cut, type Finding } from "./things.ts";
import { headsShown, type WordRead } from "./word-read.ts";

interface Section {
  /** The page number it starts at; null where its pages count on. */
  readonly start: string | null;
  readonly ownFirst: boolean;
  /** Whether it starts within a page, where what its first page is depends on the lines before it. */
  readonly within: boolean;
}

function sectionsOf(r: WordRead): Section[] {
  const n = r.view.wdoc.stories.find((s) => s.scope === "body")?.named;
  const under = (n: Named, at: number, name: string, value: string): string | null => {
    const c = child(n, at, name);
    return c < 0 ? null : (attr(n, c, "w", value) ?? "");
  };
  return n === undefined ? [] : sectionProps(n).map((at) => ({
    start: under(n, at, "w:pgNumType", "start") || null,
    ownFirst: !/^(?:0|false|off)$/u.test(under(n, at, "w:titlePg", "val") ?? "0"),
    within: under(n, at, "w:type", "val") === "continuous",
  }));
}

/** The first words of each section. */
function openings({ paras }: WordRead): string[] {
  const out: string[] = [];
  let at = 0;
  for (const p of paras) {
    if (p.said !== "") out[at] ??= p.said;
    if (p.para.sect >= 0) at++;
  }
  return out;
}

type Heads = ReturnType<typeof headsShown>;
/** The words in the header and footer of a section's first page, or of its others. */
const shownIn = (heads: Heads, k: number, pages: "first" | "other"): string =>
  heads.filter((h) => h.section === k + 1 && (pages === "first") === (h.pages === "first")).flatMap((h) => h.lines).filter((l) => l !== "").join(" / ");

/** The first page had a header and footer of its own, or none, and shows those of the other pages now. */
export function firstPageLost(was: WordRead, now: WordRead): Finding[] {
  const [had, has] = [sectionsOf(was)[0], sectionsOf(now)[0]];
  const opens = openings(now)[0] ?? "";
  if (had?.ownFirst !== true || has?.ownFirst !== false || opens === "" || openings(was)[0] !== opens) return [];
  const [own, shows] = [shownIn(headsShown(was), 0, "first"), shownIn(headsShown(now), 0, "other")];
  if (shows === "" || own === shows) return [];
  return [{
    key: "first page lost",
    at: "page 1",
    seen: `it shows the header or footer of the other pages now, "${cut(shows, 60)}", where it had ${own === "" ? "none" : `its own, "${cut(own, 60)}"`}: the first section lost its w:titlePg`,
    fix: `Set it again (python-docx: section.different_first_page_header_footer = True)${own === "" ? "" : ", with the first page's own header or footer"}, unless page 1 is to look like the others`,
    rank: 1,
  }];
}

export function copiedSections(was: WordRead, now: WordRead): Finding[] {
  const [had, has] = [sectionsOf(was), sectionsOf(now)];
  if (had.length === 0 || has.length <= had.length) return [];
  const opens = openings(now);
  const from = (k: number): string => `"${cut(opens[k] ?? "", 40)}"`;
  /** The first section after the first one that a copy gave `is`, where none of the old file's had it. */
  const copied = (is: (s: Section, before: Section) => boolean, own: (s: Section) => boolean): number =>
    had.slice(1).some(own) ? -1 : has.findIndex((s, k) => { const before = has[k - 1]; return before !== undefined && !s.within && (opens[k] ?? "") !== "" && is(s, before); });
  const heads = headsShown(now);
  const counts = now.view.wdoc.stories.some((s) => /^(?:hdr|ftr)/u.test(s.scope) && fieldsIn(s.named).some((f) => f.name === "PAGE"));
  const again = counts ? copied((s, before) => s.start !== null && s.start === before.start, (s) => s.start !== null) : -1;
  const first = copied((s, before) => s.ownFirst && before.ownFirst, (s) => s.ownFirst);
  const [top, others] = first < 0 ? ["", ""] : [shownIn(heads, first, "first"), shownIn(heads, first, "other")];
  return [
    ...(again < 0 ? [] : [{ key: `copied start ${opens[again] ?? ""}`, at: "the text", seen: `the pages count from ${has[again]?.start ?? ""} again from ${from(again)} on: the new section has the page start of the one it was copied from`, fix: "Take w:start off the new section's w:pgNumType, unless its pages are to count anew", rank: 1 as const }]),
    ...(first < 0 || top === others ? [] : [{ key: `copied first page ${opens[first] ?? ""}`, at: "the text", seen: `the page that ${from(first)} opens shows ${top === "" ? "neither header nor footer, as the file's first page" : `the header or footer of the file's first page, "${cut(top, 60)}"`}: the new section was copied from the first one`, fix: "Take w:titlePg out of the new section (python-docx: section.different_first_page_header_footer = False), unless it is to open with a page of its own kind", rank: 1 as const }]),
  ];
}
