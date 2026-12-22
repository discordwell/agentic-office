// What stands in an OpenDocument text (.odt): its words by story, and its tables, pictures, notes, comments and tracked
// words. A deletion's words stand in a list at the head of the text and are read where its mark stands in the text, an
// insertion's between two marks.
import { DocTally } from "./doc-tally.ts";
import { Fields } from "./fields.ts";
import { odfParts } from "./odf.ts";
import type { DocStands, OldRead, Story } from "./types.ts";
import { walkXml } from "./walk.ts";

/** Holds no words a reader sees in the text: a note's own number, a comment's author, a form, a picture's title. */
const PASSED = new Set([
  "text:note-citation",
  "dc:creator",
  "dc:date",
  "meta:creator-initials",
  "loext:sender-initials",
  "office:forms",
  "office:scripts",
  "office:binary-data",
  "office:change-info",
  "svg:title",
  "svg:desc",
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

function storiesInto(tally: DocTally, xml: string, headers: boolean): boolean {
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
      if (PASSED.has(name)) return false;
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
        if (/^[a-z][a-z0-9+.-]+:/iu.test(attr("xlink:href") ?? "")) tally.linked++;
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
  const read = storiesInto(tally, odf.parts.content, false);
  storiesInto(tally, odf.parts.styles, true);
  return read
    ? { kind: "read", stands: tally.stands(odf.parts.macros) }
    : { kind: "unread", why: "its content.xml is damaged" };
}
