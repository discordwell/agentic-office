// What stands in an OpenDocument text (.odt): its words by story, and its tables, pictures, notes, comments and tracked
// words. A deletion's words stand in a list at the head of the text and are read where its mark stands in the text, an
// insertion's between two marks.
import { DocTally } from "./doc-tally.ts";
import { Fields } from "./fields.ts";
import { isElsewhere, odfParts, UNSHOWN } from "./odf.ts";
import type { DocStands, OldRead, Story } from "./types.ts";
import { walkXml } from "./walk.ts";

/** Holds no words a reader sees in the text: a note's own number, a change's author, a number drawn anew. */
const PASSED = new Set([
  ...UNSHOWN,
  "text:note-citation",
  "office:scripts",
  "office:change-info",
  "text:sequence-decls",
  "text:page-number",
  "text:page-count",
  "text:time",
  "text:variable-decls",
  "text:user-field-decls",
]);
const OBJECTS = new Set(["draw:object", "draw:object-ole"]);
const GAPS = new Set(["text:p", "text:h", "text:tab", "text:line-break", "text:s"]);
/** The three marks of a field LibreOffice took from a Word file, its instruction in a parameter of the first. */
const FIELD_MARKS: Readonly<Record<string, string>> = {
  "field:fieldmark-start": "begin",
  "field:fieldmark-separator": "separate",
  "field:fieldmark-end": "end",
};
const HEADERS = /^style:(?:header|footer)(?:-left|-first)?$/u;

/** The kinds of page that the text has: those that its paragraphs and tables begin, each with those that follow it, and the usual one. */
function pagesUsed(content: string, styles: string): ReadonlySet<string> {
  const next = new Map([...styles.matchAll(/<style:master-page\b[^>]*>/gu)].map(([tag]) => [/\bstyle:name="([^"]*)"/u.exec(tag)?.[1] ?? "", /\bstyle:next-style-name="([^"]*)"/u.exec(tag)?.[1]] as const));
  const begun = [...`${content}${styles}`.matchAll(/\bstyle:master-page-name="([^"]+)"/gu)].map((m) => m[1] ?? "");
  const used = new Set<string>();
  for (const first of ["Standard", ...begun]) for (let on: string | undefined = first; on !== undefined && !used.has(on); on = next.get(on)) used.add(on);
  return used;
}

function storiesInto(tally: DocTally, xml: string, pages: ReadonlySet<string> | null): boolean {
  const headers = pages !== null;
  const stories: Story[] = headers ? [] : ["text"];
  const inserts = new Set<string>();
  /** What each deletion took out, by its region, and the one being read. */
  const deleted = new Map<string, string>();
  let taken: string | null = null;
  let paragraphs = 0;
  let region = "";
  let framed = 0;
  const fields = new Fields();
  return walkXml(xml, {
    open(name, attr) {
      if (PASSED.has(name) || (name === "style:master-page" && pages?.has(attr("style:name") ?? "") === false)) return false;
      if (taken !== null) {
        // A deletion's second paragraph begins where the first one's end was taken out.
        if (name === "text:p" || name === "text:h" ? paragraphs++ > 0 : GAPS.has(name)) taken += " ";
        return true;
      }
      if (GAPS.has(name)) tally.gap(stories.at(-1) ?? "text");
      if (headers && HEADERS.test(name)) stories.push("headers");
      if (name === "text:note") {
        tally.things[attr("text:note-class") === "endnote" ? "endnotes" : "footnotes"]++;
        stories.push("notes");
      }
      if (name === "office:annotation") {
        if (!headers) tally.things.comments++;
        stories.push("comments");
      }
      if (name === "table:table" && stories.length > 0) tally.table(1);
      if (name === "draw:frame") framed = 0;
      if (OBJECTS.has(name) && stories.length > 0) {
        tally.things.objects++;
        // The picture beside it is what the object looks like.
        framed = 1;
        return false;
      }
      // A frame may hold one picture in two forms, the second for a program that cannot draw the first.
      if (name === "draw:image" && stories.length > 0 && ++framed === 1) {
        tally.things.pictures++;
        if (isElsewhere(attr("xlink:href"))) tally.linked++;
      }
      if (name === "text:changed-region") region = attr("text:id") ?? attr("xml:id") ?? "";
      if (name === "text:insertion") inserts.add(region);
      if (FIELD_MARKS[name] !== undefined) fields.mark(FIELD_MARKS[name]);
      if (name === "field:param" && attr("field:name")?.endsWith(".field.code") === true) fields.ask(attr("field:value") ?? "");
      if (name === "text:date" && attr("text:fixed") !== "true") return false;
      if (name === "text:deletion") [taken, paragraphs] = ["", 0];
      if (name === "text:change") {
        // Words put in and taken out again stand in one region under both.
        const id = attr("text:change-id") ?? "";
        const put = inserts.has(id) ? 1 : 0;
        tally.change(put, 1);
        tally.add(deleted.get(id) ?? "", stories.at(-1) ?? "text");
        tally.change(-put, -1);
      }
      if (name === "text:change-start" && inserts.has(attr("text:change-id") ?? "")) tally.change(1, 0);
      if (name === "text:change-end" && inserts.has(attr("text:change-id") ?? "")) tally.change(-1, 0);
      return true;
    },
    close(name) {
      if (name === "text:deletion") {
        deleted.set(region, taken ?? "");
        taken = null;
      }
      if (taken !== null) return;
      if (GAPS.has(name)) tally.gap(stories.at(-1) ?? "text");
      if (name === "text:note" || name === "office:annotation" || (headers && HEADERS.test(name))) stories.pop();
      if (name === "table:table" && stories.length > 0) tally.table(-1);
    },
    text(s) {
      if (taken !== null) {
        taken += s;
        return;
      }
      const story = stories.at(-1);
      if (story !== undefined && !fields.drawn) tally.add(s, story);
    },
  });
}

export function odtStands(bytes: Uint8Array): OldRead<DocStands> {
  const odf = odfParts(bytes);
  if (!odf.ok) return odf.read;
  const tally = new DocTally();
  const read = storiesInto(tally, odf.parts.content, null);
  storiesInto(tally, odf.parts.styles, pagesUsed(odf.parts.content, odf.parts.styles));
  return read
    ? { kind: "read", stands: tally.stands(odf.parts.macros) }
    : { kind: "unread", why: "its content.xml is damaged" };
}
