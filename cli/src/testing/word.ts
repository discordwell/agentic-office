// A small Word file of one fault's shape for ao's tests: the new-file starter (styles, numbering, settings, an A4
// page) with its body replaced by hand-written WordprocessingML, and its main part read back from a saved file.
import { readFileSync, writeFileSync } from "node:fs";
import type { OpenDocument } from "@agentic-office/contracts";
import {
  CONTENT_TYPES_PART,
  DEFAULT_LIMITS,
  docxStarter,
  mainDocumentPart,
  openPackage,
  partXml,
  replaceParts,
  savePackage,
  XML_DECLARATION,
  type PartEdit,
} from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { written } from "./files.ts";

const NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"';
const SECTION =
  '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';

/** A part's text, with `add` put before its last closing tag. */
function added(doc: OpenDocument, part: PartName, add: string): string {
  const read = partXml(doc, part);
  const text = read?.ok === true ? read.xml.text : "";
  const at = text.lastIndexOf("</");
  return `${text.slice(0, at)}${add}${text.slice(at)}`;
}

/** The file's properties the test names. */
export interface WordProps {
  readonly author?: string;
  readonly company?: string;
  readonly subject?: string;
  readonly lastModifiedBy?: string;
  readonly manager?: string;
}

/** An element of this text, or nothing when the text is undefined. */
const el = (name: string, text: string | undefined): string =>
  text === undefined ? "" : `<${name}>${text}</${name}>`;

/** The property parts for this title and these properties, and what registers them: relationships, content types. */
function propertyEdits(doc: OpenDocument, title: string, props: WordProps): PartEdit[] {
  const rels = "/_rels/.rels" as PartName;
  const core = `<dc:title>${title}</dc:title>${el("dc:subject", props.subject)}${el("dc:creator", props.author)}${el("cp:lastModifiedBy", props.lastModifiedBy)}`;
  const edits: PartEdit[] = [
    {
      part: "/docProps/core.xml" as PartName,
      text: `${XML_DECLARATION}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">${core}</cp:coreProperties>`,
    },
  ];
  const links = [
    '<Relationship Id="rIdCore" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>',
  ];
  if (props.company !== undefined || props.manager !== undefined) {
    edits.push({
      part: "/docProps/app.xml" as PartName,
      text: `${XML_DECLARATION}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">${el("Manager", props.manager)}${el("Company", props.company)}</Properties>`,
    });
    links.push(
      '<Relationship Id="rIdApp" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>',
    );
  }
  return [...edits, { part: rels, text: added(doc, rels, links.join("")) }];
}

/** A footnotes part of Word's two separators and one note a text, note k with id k + 1. */
function footnotes(notes: readonly string[]): string {
  const sep = (id: number, kind: string, mark: string): string =>
    `<w:footnote w:type="${kind}" w:id="${id}"><w:p><w:r>${mark}</w:r></w:p></w:footnote>`;
  const note = (text: string, k: number): string =>
    `<w:footnote w:id="${k + 1}"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> ${text}</w:t></w:r></w:p></w:footnote>`;
  const all = [
    sep(-1, "separator", "<w:separator/>"),
    sep(0, "continuationSeparator", "<w:continuationSeparator/>"),
    ...notes.map(note),
  ];
  return `${XML_DECLARATION}<w:footnotes ${NS}>${all.join("")}</w:footnotes>`;
}

/** The edits that add a footnotes part: the part, its relationship and its content type. */
function noteEdits(doc: OpenDocument, dir: string, notes: readonly string[]): PartEdit[] {
  const rels = `${dir}/_rels/document.xml.rels` as PartName;
  return [
    { part: `${dir}/footnotes.xml` as PartName, text: footnotes(notes) },
    {
      part: rels,
      text: added(
        doc,
        rels,
        '<Relationship Id="rIdNotes1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>',
      ),
    },
    {
      part: CONTENT_TYPES_PART,
      text: added(
        doc,
        CONTENT_TYPES_PART,
        `<Override PartName="${dir}/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>`,
      ),
    },
  ];
}

/** A file with footnotes: its body holds `<w:footnoteReference w:id="k"/>` runs for note k, counted from 1. */
export function wordFileWithNotes(name: string, blocks: string, notes: readonly string[]): string {
  const opened = openPackage(docxStarter("a4"), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const doc = opened.doc;
  const part = mainDocumentPart(doc);
  const dir = part.slice(0, part.lastIndexOf("/"));
  const text = `${XML_DECLARATION}<w:document ${NS}><w:body>${blocks}${SECTION}</w:body></w:document>`;
  const r = replaceParts(doc, [{ part, text }, ...noteEdits(doc, dir, notes)]);
  if (!r.ok) throw new Error(r.refusal.detail);
  return written(name, savePackage(r.doc));
}

/**
 * `name` in a folder of its own, its body these blocks (w, r, w14, v, m and wp bound, as Word binds them) and one A4
 * section; with `header`, the section's header holds those blocks (`lastRefers` false: the blocks' own section
 * properties refer to it, as rIdHeader1); with `title`, the file's core properties hold that title, and `props` more.
 */
export function wordFile(
  name: string,
  blocks: string,
  header?: string,
  title?: string,
  props: WordProps = {},
  lastRefers = true,
): string {
  const opened = openPackage(docxStarter("a4"), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const doc = opened.doc;
  const part = mainDocumentPart(doc);
  const dir = part.slice(0, part.lastIndexOf("/"));
  const ref =
    header === undefined || !lastRefers
      ? ""
      : '<w:headerReference w:type="default" r:id="rIdHeader1"/>';
  const section = SECTION.replace("<w:sectPr>", `<w:sectPr>${ref}`);
  const text = `${XML_DECLARATION}<w:document ${NS}><w:body>${blocks}${section}</w:body></w:document>`;
  const edits: PartEdit[] = [{ part, text }];
  const types = CONTENT_TYPES_PART;
  const overrides = [
    ...(header === undefined
      ? []
      : [
          `<Override PartName="${dir}/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>`,
        ]),
    ...(title === undefined
      ? []
      : [
          '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>',
        ]),
    ...(title === undefined || (props.company === undefined && props.manager === undefined)
      ? []
      : [
          '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>',
        ]),
  ];
  if (overrides.length > 0)
    edits.push({ part: types, text: added(doc, types, overrides.join("")) });
  if (title !== undefined) edits.push(...propertyEdits(doc, title, props));
  if (header !== undefined) {
    const rels = `${dir}/_rels/document.xml.rels` as PartName;
    edits.push(
      {
        part: `${dir}/header1.xml` as PartName,
        text: `${XML_DECLARATION}<w:hdr ${NS}>${header}</w:hdr>`,
      },
      {
        part: rels,
        text: added(
          doc,
          rels,
          '<Relationship Id="rIdHeader1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>',
        ),
      },
    );
  }
  const r = replaceParts(doc, edits);
  if (!r.ok) throw new Error(r.refusal.detail);
  return written(name, savePackage(r.doc));
}

/** A header or footer part of a test file: its relationship id, its file beside the main part, its blocks. */
export interface StoryPart {
  readonly id: string;
  readonly file: string;
  readonly kind: "header" | "footer";
  readonly blocks: string;
  /** Its own relationships, as Relationship elements. */
  readonly rels?: string;
}

/** More of a test file: its footnotes (note k with id k, from 1), and its core properties' title and more. */
export interface MoreParts {
  readonly notes?: readonly string[];
  readonly title?: string;
  readonly props?: WordProps;
}

/**
 * `name` with this body, which holds every section's properties and their references (w and r bound), these
 * header and footer parts, and `more`.
 */
export function wordFileWithParts(
  name: string,
  body: string,
  parts: readonly StoryPart[],
  more: MoreParts = {},
): string {
  const opened = openPackage(docxStarter("a4"), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const doc = opened.doc;
  const part = mainDocumentPart(doc);
  const dir = part.slice(0, part.lastIndexOf("/"));
  const rels = `${dir}/_rels/document.xml.rels` as PartName;
  const ML = "application/vnd.openxmlformats-officedocument.wordprocessingml";
  const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const root = (p: StoryPart): string => (p.kind === "header" ? "w:hdr" : "w:ftr");
  const edits: PartEdit[] = [
    { part, text: `${XML_DECLARATION}<w:document ${NS}><w:body>${body}</w:body></w:document>` },
    {
      part: CONTENT_TYPES_PART,
      text: added(
        doc,
        CONTENT_TYPES_PART,
        parts
          .map((p) => `<Override PartName="${dir}/${p.file}" ContentType="${ML}.${p.kind}+xml"/>`)
          .join(""),
      ),
    },
    {
      part: rels,
      text: added(
        doc,
        rels,
        parts
          .map((p) => `<Relationship Id="${p.id}" Type="${REL}/${p.kind}" Target="${p.file}"/>`)
          .join(""),
      ),
    },
    ...parts.flatMap((p): PartEdit[] => [
      {
        part: `${dir}/${p.file}` as PartName,
        text: `${XML_DECLARATION}<${root(p)} ${NS}>${p.blocks}</${root(p)}>`,
      },
      ...(p.rels === undefined
        ? []
        : [
            {
              part: `${dir}/_rels/${p.file}.rels` as PartName,
              text: `${XML_DECLARATION}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${p.rels}</Relationships>`,
            },
          ]),
    ]),
  ];
  let r = replaceParts(doc, edits);
  if (!r.ok) throw new Error(r.refusal.detail);
  // Each step edits the relationships or the content types the step before wrote, so each goes on the last's result.
  const { notes, title, props } = more;
  const steps: ((d: OpenDocument) => PartEdit[])[] = [
    ...(notes === undefined ? [] : [(d: OpenDocument) => noteEdits(d, dir, notes)]),
    ...(title === undefined
      ? []
      : [
          (d: OpenDocument): PartEdit[] => [
            {
              part: CONTENT_TYPES_PART,
              text: added(
                d,
                CONTENT_TYPES_PART,
                '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>',
              ),
            },
            ...propertyEdits(d, title, props ?? {}),
          ],
        ]),
  ];
  for (const step of steps) {
    r = replaceParts(r.doc, step(r.doc));
    if (!r.ok) throw new Error(r.refusal.detail);
  }
  return written(name, savePackage(r.doc));
}

/** A part's markup of a Word file on disk, its main part when none is named. */
export function mainXml(file: string, name?: string): string {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const read = partXml(opened.doc, name ?? mainDocumentPart(opened.doc));
  return read?.ok === true ? read.xml.text : "";
}

/** A Word file on disk with its styles part's text, or another's, passed through `edit`. */
export function editStyles(file: string, edit: (xml: string) => string, name = "/word/styles.xml"): void {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const part = name as PartName;
  const read = partXml(opened.doc, part);
  const r = replaceParts(opened.doc, [
    { part, text: edit(read?.ok === true ? read.xml.text : "") },
  ]);
  if (!r.ok) throw new Error(r.refusal.detail);
  writeFileSync(file, savePackage(r.doc));
}

/** The same for its text. */
export const editMain = (file: string, edit: (xml: string) => string): void => editStyles(file, edit, "/word/document.xml");

/** The Word file on disk with these w:style elements added to its styles part. */
export const withStyles = (file: string, styles: string): void =>
  editStyles(file, (xml) => xml.replace("</w:styles>", `${styles}</w:styles>`));

/** Adds to the file on disk a comments part of these w:comment elements, as Word writes one. */
export function withComments(file: string, comments: string): void {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const doc = opened.doc;
  const part = mainDocumentPart(doc);
  const dir = part.slice(0, part.lastIndexOf("/"));
  const rels = `${dir}/_rels/document.xml.rels` as PartName;
  const r = replaceParts(doc, [
    {
      part: `${dir}/comments.xml` as PartName,
      text: `${XML_DECLARATION}<w:comments ${NS}>${comments}</w:comments>`,
    },
    {
      part: rels,
      text: added(
        doc,
        rels,
        '<Relationship Id="rIdComments1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>',
      ),
    },
    {
      part: CONTENT_TYPES_PART,
      text: added(
        doc,
        CONTENT_TYPES_PART,
        `<Override PartName="${dir}/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>`,
      ),
    },
  ]);
  if (!r.ok) throw new Error(r.refusal.detail);
  writeFileSync(file, savePackage(r.doc));
}
