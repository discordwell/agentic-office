// What stands in the .docx made from an old document: the words of its stories, its tables, pictures, notes, comments
// and tracked words, read from its own parts.
import type { OpenDocument } from "@agentic-office/contracts";
import { mainDocumentPart, packageParts, partXml, relationshipsOf } from "../../core/opc/index.ts";
import { DocTally } from "./doc-tally.ts";
import { Fields } from "./fields.ts";
import type { DocStands, Story } from "./types.ts";
import { walkXml } from "./walk.ts";

const PART = /wordprocessingml\.(document\.main|header|footer|footnotes|endnotes|comments)\+xml$/u;
const STORY: Readonly<Record<string, Story>> = {
  "document.main": "text",
  header: "headers",
  footer: "headers",
  footnotes: "notes",
  endnotes: "notes",
  comments: "comments",
};
const BREAKS = new Set(["w:tab", "w:br", "w:cr", "w:p"]);
const COUNTED = { "w:footnote": "footnotes", "w:endnote": "endnotes", "w:comment": "comments" } as const;
const FIRST_FORM = new Set(["mc:AlternateContent", "mc:Choice"]);
/** A file of another program, a chart and an equation: one object each, whatever draws it. */
const OBJECTS = new Set(["w:object", "c:chart", "m:oMath"]);
const isCounted = (name: string): name is keyof typeof COUNTED => Object.hasOwn(COUNTED, name);
/** A drawing's place on the page, and the instruction of a field taken out. */
const PASSED = new Set(["w:delInstrText", "wp:align", "wp:posOffset", "wp14:pctWidth", "wp14:pctHeight"]);

function partInto(tally: DocTally, xml: string, story: Story): void {
  let [shown, asking] = [false, false];
  const fields = new Fields();
  walkXml(xml, {
    open(name, attr) {
      if (name === "w:instrText") asking = true;
      if (name === "w:fldChar") fields.mark(attr("w:fldCharType"));
      if (name === "w:fldSimple") fields.simple(attr("w:instr") ?? "");
      // A drawing may stand in two forms, the second for a program that cannot draw the first.
      if (PASSED.has(name) || (name.startsWith("mc:") && !FIRST_FORM.has(name))) return false;
      if (OBJECTS.has(name)) {
        tally.things.objects++;
        return false;
      }
      if (BREAKS.has(name)) tally.gap(story);
      if (name === "w:noBreakHyphen") tally.add("-", story);
      if (name === "w:t" || name === "w:delText") shown = true;
      if (name === "w:tbl") tally.table(1);
      if (name === "w:ins" || name === "w:moveTo") tally.change(1, 0);
      if (name === "w:del" || name === "w:moveFrom") tally.change(0, 1);
      if (name === "pic:pic" || name === "v:imagedata") tally.things.pictures++;
      if (name === "a:blip" && attr("r:link") !== undefined && attr("r:embed") === undefined) tally.linked++;
      // A note with a type is a line Word draws above the notes, none of the document's.
      if (isCounted(name)) {
        if (attr("w:type") !== undefined && attr("w:type") !== "normal") return false;
        tally.things[COUNTED[name]]++;
      }
      return true;
    },
    close(name) {
      if (name === "w:t" || name === "w:delText") shown = false;
      if (name === "w:p") tally.gap(story);
      if (name === "w:instrText") asking = false;
      if (name === "w:fldSimple") fields.mark("end");
      if (name === "w:tbl") tally.table(-1);
      if (name === "w:ins" || name === "w:moveTo") tally.change(-1, 0);
      if (name === "w:del" || name === "w:moveFrom") tally.change(0, -1);
    },
    text(s) {
      if (asking) fields.ask(s);
      if (shown && !fields.drawn) tally.add(s, story);
    },
  });
}

/** The headers and footers that a section has: one that none has any more shows on no page. */
function runningOf(doc: OpenDocument): ReadonlySet<string> {
  const main = mainDocumentPart(doc);
  const read = partXml(doc, main);
  const ids = new Set(read?.ok === true ? [...read.xml.text.matchAll(/<w:(?:header|footer)Reference\b[^>]*?\b\w+:id="([^"]+)"/gu)].map((m) => m[1]) : []);
  return new Set(relationshipsOf(doc, main).flatMap((r) => (r.part !== null && ids.has(r.id) ? [String(r.part)] : [])));
}

export function docxStands(doc: OpenDocument): DocStands {
  const tally = new DocTally();
  const running = runningOf(doc);
  for (const part of packageParts(doc)) {
    const story = STORY[PART.exec(part.contentType ?? "")?.[1] ?? ""];
    if (story === "headers" && !running.has(part.name)) continue;
    const read = story === undefined ? undefined : partXml(doc, part.name);
    if (story !== undefined && read?.ok === true) partInto(tally, read.xml.text, story);
  }
  return tally.stands(packageParts(doc).some((p) => /vbaProject/iu.test(p.name)));
}
