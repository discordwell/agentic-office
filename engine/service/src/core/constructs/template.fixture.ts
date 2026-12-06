// Footnotes, endnotes, styles and a custom XML part are each optional, so a test can write into a package with or
// without them.
import { strToU8, zipSync } from "fflate";
import type { DocState } from "@agentic-office/contracts";
import { openStories } from "../comments/stories.fixture.ts";

const NS = [
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"',
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"',
  'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"',
  'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"',
].join(" ");
const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const ML = "application/vnd.openxmlformats-officedocument.wordprocessingml";

export const p = (...runs: string[]): string => `<w:p>${runs.join("")}</w:p>`;
export const r = (text: string, rPr = ""): string =>
  `<w:r>${rPr}<w:t xml:space="preserve">${text}</w:t></w:r>`;

/** An inline control: its tag, title, kind element and lock, and its content runs. */
export function control(tag: string, content: string, extra = "", placeholder = false): string {
  const pr = `<w:sdtPr><w:alias w:val="${tag} title"/><w:tag w:val="${tag}"/><w:id w:val="${tag.length + 100}"/>${extra}${placeholder ? "<w:showingPlcHdr/>" : ""}</w:sdtPr>`;
  return `<w:sdt>${pr}<w:sdtContent>${content}</w:sdtContent></w:sdt>`;
}

const PLACEHOLDER = '<w:rPr><w:rStyle w:val="PlaceholderText"/></w:rPr>';
const field = (instr: string, result: string): string =>
  `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve">${instr}</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${r(result, "<w:rPr><w:b/></w:rPr>")}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;

type BodyKey =
  | "client"
  | "plain"
  | "combo"
  | "drop"
  | "date"
  | "check"
  | "locked"
  | "repeat"
  | "merge"
  | "simple"
  | "tag"
  | "link"
  | "bookmark"
  | "plainText"
  | "second"
  | "table"
  | "block";

export const BODY: { readonly [K in BodyKey]: string } = {
  client: p(
    r("Client: "),
    control("client", r("Click to enter a name.", PLACEHOLDER), "", true),
    r("."),
  ),
  plain: p(r("Case number: "), control("caseno", r("0000"), "<w:text/>"), r(".")),
  combo: p(
    r("Office: "),
    control(
      "office",
      r("North"),
      '<w:comboBox><w:listItem w:displayText="North" w:value="N"/><w:listItem w:displayText="South" w:value="S"/></w:comboBox>',
    ),
  ),
  drop: p(
    r("Priority: "),
    control(
      "priority",
      r("Low"),
      '<w:dropDownList><w:listItem w:displayText="Low" w:value="low"/><w:listItem w:displayText="High" w:value="high"/></w:dropDownList>',
    ),
  ),
  date: p(
    r("Due: "),
    control(
      "due",
      r("Pick a date"),
      '<w:date w:fullDate="2026-01-01T00:00:00Z"><w:dateFormat w:val="M/d/yyyy"/></w:date>',
    ),
  ),
  check: p(
    r("Approved: "),
    control("approved", r("☐"), '<w14:checkbox><w14:checked w14:val="0"/></w14:checkbox>'),
  ),
  locked: p(
    r("Department: "),
    control("department", r("Department of Health"), '<w:lock w:val="contentLocked"/>'),
  ),
  repeat: p(
    r("Signed: "),
    control("signer", r("Name"), ""),
    r(" and "),
    control("signer", r("Name"), ""),
    r(" and "),
    control("signer", r("Name"), ""),
  ),
  merge: p(r("Dear "), field(" MERGEFIELD  FirstName  \\* MERGEFORMAT ", "«FirstName»"), r(",")),
  simple: p(
    r("Ref: "),
    '<w:fldSimple w:instr=" MERGEFIELD RefNo "><w:r><w:t>«RefNo»</w:t></w:r></w:fldSimple>',
  ),
  tag: p(
    r("Amount due: {{am"),
    r("ount}}", "<w:rPr><w:i/></w:rPr>"),
    r(" by the end of the month."),
  ),
  link: p(
    r("See "),
    `<w:hyperlink r:id="rLink"><w:r><w:t>the portal</w:t></w:r></w:hyperlink>`,
    r(" for forms."),
  ),
  bookmark: p(
    '<w:bookmarkStart w:id="0" w:name="Rules"/>',
    r("Rules of the program."),
    '<w:bookmarkEnd w:id="0"/>',
  ),
  plainText: p(r("Clinics shall report Class A conditions within 24 hours.")),
  second: p(r("Reports go to the duty officer by telephone.")),
  table: `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/></w:tblGrid><w:tr><w:tc><w:tcPr/>${p(r("A cell that cites the rule."))}</w:tc></w:tr></w:tbl>`,
  block: `<w:sdt><w:sdtPr><w:alias w:val="Summary"/><w:tag w:val="summary"/><w:showingPlcHdr/></w:sdtPr><w:sdtContent>${p(r("Summary goes here.", PLACEHOLDER))}${p(r("Second line."))}</w:sdtContent></w:sdt>`,
};

export interface TemplateParts {
  /** Footnotes and endnotes parts, each with one note the body refers to. */
  readonly notes?: boolean;
  /** A styles part with the note styles and Hyperlink. */
  readonly styles?: boolean;
  /** A custom XML entries part in this namespace. */
  readonly custom?: string;
  /** The body, in place of every BODY paragraph. */
  readonly body?: string;
}

const STYLES = `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="FootnoteText"><w:name w:val="footnote text"/></w:style><w:style w:type="character" w:styleId="FootnoteReference"><w:name w:val="footnote reference"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="EndnoteText"><w:name w:val="endnote text"/></w:style><w:style w:type="character" w:styleId="EndnoteReference"><w:name w:val="endnote reference"/></w:style><w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/></w:style><w:style w:type="character" w:styleId="PlaceholderText"><w:name w:val="Placeholder Text"/></w:style>`;
const SEPARATORS = (kind: "footnote" | "endnote"): string =>
  `<w:${kind} w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:${kind}><w:${kind} w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:${kind}>`;
const MARK = (kind: "footnote" | "endnote"): string =>
  `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:${kind}Ref/></w:r>`;

/** The template's bytes. */
export function templateDocx(parts: TemplateParts = {}): Uint8Array {
  const notes = parts.notes === true;
  const noted = notes
    ? p(
        r("A rule with a note."),
        '<w:r><w:footnoteReference w:id="1"/></w:r>',
        r(" And an endnote."),
        '<w:r><w:endnoteReference w:id="1"/></w:r>',
      )
    : "";
  const body = (parts.body ?? Object.values(BODY).join("")) + noted;
  const sect = '<w:sectPr><w:headerReference w:type="default" r:id="rHdr"/></w:sectPr>';
  const extra: [string, string, string, string, string][] = [
    [
      "header1.xml",
      `${REL}/header`,
      `${ML}.header+xml`,
      "w:hdr",
      p(r("Memo for "), control("hdrname", r("Name"))),
    ],
  ];
  if (notes)
    extra.push(
      [
        "footnotes.xml",
        `${REL}/footnotes`,
        `${ML}.footnotes+xml`,
        "w:footnotes",
        `${SEPARATORS("footnote")}<w:footnote w:id="1">${p(MARK("footnote"), r(" The existing note."))}</w:footnote>`,
      ],
      [
        "endnotes.xml",
        `${REL}/endnotes`,
        `${ML}.endnotes+xml`,
        "w:endnotes",
        `${SEPARATORS("endnote")}<w:endnote w:id="1">${p(MARK("endnote"), r(" The existing endnote."))}</w:endnote>`,
      ],
    );
  if (parts.styles === true)
    extra.push(["styles.xml", `${REL}/styles`, `${ML}.styles+xml`, "w:styles", STYLES]);
  const files: Record<string, Uint8Array> = {};
  const rels = extra.map(
    ([f, type], i) => `<Relationship Id="rX${i}" Type="${type}" Target="${f}"/>`,
  );
  rels[0] = `<Relationship Id="rHdr" Type="${REL}/header" Target="header1.xml"/>`;
  rels.push(
    `<Relationship Id="rLink" Type="${REL}/hyperlink" Target="https://portal.example.gov/forms" TargetMode="External"/>`,
  );
  const overrides = extra.map(([f, , t]) => `<Override PartName="/word/${f}" ContentType="${t}"/>`);
  if (parts.custom !== undefined) {
    rels.push(`<Relationship Id="rCx" Type="${REL}/customXml" Target="../customXml/item1.xml"/>`);
    files["customXml/item1.xml"] = strToU8(
      `${DECL}<entries xmlns="${parts.custom}"><entry key="b-1">first value</entry></entries>`,
    );
    files["customXml/itemProps1.xml"] = strToU8(
      `${DECL}<ds:datastoreItem ds:itemID="{11111111-2222-3333-4444-555555555555}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs/></ds:datastoreItem>`,
    );
    files["customXml/_rels/item1.xml.rels"] = strToU8(
      `${DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/customXmlProps" Target="itemProps1.xml"/></Relationships>`,
    );
    overrides.push(
      `<Override PartName="/customXml/itemProps1.xml" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/>`,
    );
  }
  files["[Content_Types].xml"] = strToU8(
    `${DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${ML}.document.main+xml"/>${overrides.join("")}</Types>`,
  );
  files["_rels/.rels"] = strToU8(
    `${DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`,
  );
  files["word/document.xml"] = strToU8(
    `${DECL}<w:document ${NS}><w:body>${body}${sect}</w:body></w:document>`,
  );
  files["word/_rels/document.xml.rels"] = strToU8(
    `${DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join("")}</Relationships>`,
  );
  for (const [file, , , root, inner] of extra)
    files[`word/${file}`] = strToU8(`${DECL}<${root} ${NS}>${inner}</${root}>`);
  return zipSync(files, { level: 6, mtime: new Date("2026-01-01T00:00:00Z") });
}

export const CITE_NS = "urn:ao:citations:1";

export function openTemplate(parts: TemplateParts = {}): DocState {
  return openStories(templateDocx(parts));
}
