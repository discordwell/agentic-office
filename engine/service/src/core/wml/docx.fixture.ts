// A minimal.docx around hand-written body XML, for the core's own tests: the core is never tested only on its own
// output, and these packages hold shapes the generator does not write.
import { strToU8, zipSync } from "fflate";

const W =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

export interface FixtureParts {
  /** The children of w:body. */
  readonly body: string;
  /** The children of w:styles. */
  readonly styles?: string;
  /** The children of w:numbering. */
  readonly numbering?: string;
  /** The children of w:footnotes, separators excluded. */
  readonly footnotes?: string;
  /** The children of w:comments. */
  readonly comments?: string;
  /** The children of w:settings. */
  readonly settings?: string;
}

const enc = (s: string): Uint8Array => strToU8(s);

export function docx(parts: FixtureParts): Uint8Array {
  const optional = [
    ["styles", "styles.xml", "styles+xml", parts.styles, "w:styles"],
    ["numbering", "numbering.xml", "numbering+xml", parts.numbering, "w:numbering"],
    ["footnotes", "footnotes.xml", "footnotes+xml", parts.footnotes, "w:footnotes"],
    ["comments", "comments.xml", "comments+xml", parts.comments, "w:comments"],
    ["settings", "settings.xml", "settings+xml", parts.settings, "w:settings"],
  ] as const;
  const present = optional.filter((o) => o[3] !== undefined);
  const overrides = present
    .map(
      ([, file, type]) =>
        `<Override PartName="/word/${file}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${type}"/>`,
    )
    .join("");
  const files: Record<string, Uint8Array> = {
    "[Content_Types].xml": enc(
      `${DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>${overrides}</Types>`,
    ),
    "_rels/.rels": enc(
      `${DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`,
    ),
    "word/document.xml": enc(
      `${DECL}<w:document ${W}><w:body>${parts.body}<w:sectPr/></w:body></w:document>`,
    ),
    "word/_rels/document.xml.rels": enc(
      `${DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${present
        .map(
          ([rel, file], i) =>
            `<Relationship Id="rId${i + 10}" Type="${REL}/${rel}" Target="${file}"/>`,
        )
        .join(
          "",
        )}<Relationship Id="rLink" Type="${REL}/hyperlink" Target="https://example.org/x" TargetMode="External"/></Relationships>`,
    ),
  };
  const separators =
    '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>';
  for (const [, file, , content, root] of present) {
    const inner = root === "w:footnotes" ? `${separators}${content ?? ""}` : (content ?? "");
    files[`word/${file}`] = enc(`${DECL}<${root} ${W}>${inner}</${root}>`);
  }
  return zipSync(files, { level: 6, mtime: new Date("2026-01-01T00:00:00Z") });
}

/** A paragraph of plain runs. */
export const p = (...runs: string[]): string => `<w:p>${runs.join("")}</w:p>`;
/** A run holding text. */
export const r = (text: string, rPr = ""): string =>
  `<w:r>${rPr === "" ? "" : `<w:rPr>${rPr}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`;
