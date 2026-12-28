// Small Word files for the tests of read and change: ao's own new-file starter with its body, and what else a test
// names, written by hand as WordprocessingML, and a file's part read back from its bytes.
import {
  CONTENT_TYPES_PART,
  DEFAULT_LIMITS,
  docxStarter,
  openPackage,
  partXml,
  replaceParts,
  savePackage,
  XML_DECLARATION,
  type PartEdit,
} from "@agentic-office/service/core";
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";

const NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
const PAGE =
  '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
const DIR = "/word";

function opened(bytes: Uint8Array): OpenDocument {
  const r = openPackage(bytes, DEFAULT_LIMITS);
  if (!r.ok) throw new Error(r.refusal.detail);
  return r.doc;
}

/** The text of a file's part, "/word/document.xml" where none is named. */
export function partOf(bytes: Uint8Array, part = `${DIR}/document.xml`): string {
  const read = partXml(opened(bytes), part);
  return read?.ok === true ? read.xml.text : "";
}

export const run = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
/** A paragraph of these runs; `id` its w14:paraId. */
export const para = (runs: string, { id, props = "" }: { id?: string; props?: string } = {}): string =>
  `<w:p${id === undefined ? "" : ` w14:paraId="${id}"`}>${props === "" ? "" : `<w:pPr>${props}</w:pPr>`}${runs}</w:p>`;
const char = (type: string): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
/** A field of this instruction that shows `shown`. */
export const field = (instr: string, shown: string): string =>
  `${char("begin")}<w:r><w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r>${char("separate")}${run(shown)}${char("end")}`;
export const HEADING = '<w:pStyle w:val="Heading1"/>';
/** An item of the starter's numbered list. */
export const ITEM = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr>';
export const marked = (name: string, id: number, runs: string): string =>
  `<w:bookmarkStart w:id="${id}" w:name="${name}"/>${runs}<w:bookmarkEnd w:id="${id}"/>`;
/** These runs with the comment `id` on them. */
export const commented = (id: number, runs: string): string =>
  `<w:commentRangeStart w:id="${id}"/>${runs}<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`;
/** The mark of the footnote `id`. */
export const noteMark = (id: number): string => `<w:r><w:footnoteReference w:id="${id}"/></w:r>`;
/** A link of these runs to `Made.links`' address of this id. */
export const link = (id: string, runs: string): string => `<w:hyperlink r:id="${id}">${runs}</w:hyperlink>`;
/** A table of one paragraph a cell. */
export const table = (rows: readonly (readonly string[])[]): string => {
  const cell = (text: string): string => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(run(text))}</w:tc>`;
  const grid = (rows[0] ?? []).map(() => '<w:gridCol w:w="3000"/>').join("");
  return `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${grid}</w:tblGrid>${rows.map((r) => `<w:tr>${r.map(cell).join("")}</w:tr>`).join("")}</w:tbl>`;
};
/** A tracked insertion or deletion of these words by Tove Berg. */
export const tracked = (kind: "ins" | "del", id: number, text: string): string =>
  `<w:${kind} w:id="${id}" w:author="Tove Berg" w:date="2027-03-02T09:00:00Z">${kind === "ins" ? run(text) : `<w:r><w:delText xml:space="preserve">${text}</w:delText></w:r>`}</w:${kind}>`;

/** A run that shows the file's image. */
export const picture =
  '<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="635000" cy="635000"/><wp:docPr id="1" name="Picture 1"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="1" name="Picture 1"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdImage"/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
export interface Made {
  /** The words of an SVG, the one image that `picture` shows. */
  readonly image?: string;
  readonly header?: string;
  /** Elements of settings.xml, before its last closing tag. */
  readonly settings?: string;
  /** More relationships of the whole file, as a signature's. */
  readonly rels?: string;
  /** Each comment's words by Tove Berg, by its id. */
  readonly comments?: Readonly<Record<number, string>>;
  /** Each footnote's words, by its id. */
  readonly footnotes?: Readonly<Record<number, string>>;
  /** Each link's address, by the id of its relationship. */
  readonly links?: Readonly<Record<string, string>>;
}

const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/** A Word file of these blocks and one A4 section. */
export function word(blocks: string, { header, settings, rels, comments, footnotes, image, links = {} }: Made = {}): Uint8Array {
  const doc = opened(docxStarter("a4"));
  const textOf = (part: string): string => {
    const read = partXml(doc, part);
    return read?.ok === true ? read.xml.text : "";
  };
  const adding = (part: string, more: string): PartEdit => {
    const text = textOf(part);
    const at = text.lastIndexOf("</");
    return { part: part as PartName, text: `${text.slice(0, at)}${more}${text.slice(at)}` };
  };
  const parts: { readonly name: string; readonly kind: string; readonly id: string; readonly text: string }[] = [];
  if (header !== undefined) parts.push({ name: "header1", kind: "header", id: "rIdHead", text: `<w:hdr ${NS}>${header}</w:hdr>` });
  if (comments !== undefined) {
    const by = 'w:author="Tove Berg" w:date="2027-03-01T09:00:00Z" w:initials="TB"';
    const all = Object.entries(comments).map(([id, text]) => `<w:comment w:id="${id}" ${by}>${para(run(text))}</w:comment>`);
    parts.push({ name: "comments", kind: "comments", id: "rIdSaid", text: `<w:comments ${NS}>${all.join("")}</w:comments>` });
  }
  if (footnotes !== undefined) {
    const line = (type: string, id: number, mark: string): string =>
      `<w:footnote w:type="${type}" w:id="${id}"><w:p><w:r><w:${mark}/></w:r></w:p></w:footnote>`;
    const all = Object.entries(footnotes).map(([id, text]) => `<w:footnote w:id="${id}">${para(`<w:r><w:footnoteRef/></w:r>${run(` ${text}`)}`)}</w:footnote>`);
    const lines = line("separator", -1, "separator") + line("continuationSeparator", 0, "continuationSeparator");
    parts.push({ name: "footnotes", kind: "footnotes", id: "rIdNotes", text: `<w:footnotes ${NS}>${lines}${all.join("")}</w:footnotes>` });
  }
  const refers = header === undefined ? "" : '<w:headerReference w:type="default" r:id="rIdHead"/>';
  const body = `${blocks}<w:sectPr>${refers}${PAGE}</w:sectPr>`;
  const edits: PartEdit[] = [
    { part: `${DIR}/document.xml` as PartName, text: `${XML_DECLARATION}<w:document ${NS}><w:body>${body}</w:body></w:document>` },
    ...parts.map(({ name, text }): PartEdit => ({ part: `${DIR}/${name}.xml` as PartName, text: `${XML_DECLARATION}${text}` })),
  ];
  const types = parts.map(
    ({ name, kind }) =>
      `<Override PartName="${DIR}/${name}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml"/>`,
  );
  const relations = [
    ...parts.map(({ name, kind, id }) => `<Relationship Id="${id}" Type="${REL}/${kind}" Target="${name}.xml"/>`),
    ...Object.entries(links).map(([id, to]) => `<Relationship Id="${id}" Type="${REL}/hyperlink" Target="${to}" TargetMode="External"/>`),
  ];
  if (image !== undefined) {
    edits.push({ part: `${DIR}/media/image1.svg` as PartName, text: image });
    types.push(`<Override PartName="${DIR}/media/image1.svg" ContentType="image/svg+xml"/>`);
    relations.push(`<Relationship Id="rIdImage" Type="${REL}/image" Target="media/image1.svg"/>`);
  }
  if (types.length > 0) edits.push(adding(CONTENT_TYPES_PART, types.join("")));
  if (relations.length > 0) edits.push(adding(`${DIR}/_rels/document.xml.rels`, relations.join("")));
  if (settings !== undefined) {
    const text = textOf(`${DIR}/settings.xml`);
    edits.push({ part: `${DIR}/settings.xml` as PartName, text: text.replace(/(<w:settings\b[^>]*>)/u, `$1${settings}`) });
  }
  if (rels !== undefined) edits.push(adding("/_rels/.rels", rels));
  const r = replaceParts(doc, edits);
  if (!r.ok) throw new Error(r.refusal.detail);
  return savePackage(r.doc);
}

/** The file with one part's text made another. */
export function edited(bytes: Uint8Array, part: string, by: (xml: string) => string): Uint8Array {
  const r = replaceParts(opened(bytes), [{ part: part as PartName, text: by(partOf(bytes, part)) }]);
  if (!r.ok) throw new Error(r.refusal.detail);
  return savePackage(r.doc);
}
