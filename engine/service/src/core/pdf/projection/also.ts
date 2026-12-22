// The facts header's `also` line: notes, bookmarks, attachments, tags, encryption, scripts, earlier revisions,
// linearized and the PDF/A claim. Notes to scripts are said even when there are none, so absence is stated;
// encryption is named only on an encrypted file.
import type { OutlineItem, PdfEncryption, PdfPermits } from "@agentic-office/contracts";
import { plural } from "@agentic-office/contracts/pdf-view";
import type { PdfModel } from "../read/index.ts";

const counted = (n: number, one: string, many = `${one}s`): string =>
  n === 0 ? `no ${many}` : plural(n, one, many);

const titles = (items: readonly OutlineItem[]): string[] =>
  items.flatMap((i) => [i.title, ...titles(i.children)]);
/** How many bookmark titles the line quotes. */
const TITLES = 12;

/** The bookmarks by title, which a reader of the file sees beside its pages. */
function bookmarksText(items: readonly OutlineItem[], quoted: boolean): string {
  const all = titles(items);
  if (all.length === 0) return "no bookmarks";
  if (!quoted) return plural(all.length, "bookmark");
  const more = all.length > TITLES ? `, and ${all.length - TITLES} more` : "";
  return `${plural(all.length, "bookmark")}: ${all
    .slice(0, TITLES)
    .map((t) => `"${t}"`)
    .join(", ")}${more}`;
}

/** The properties a viewer's properties pane shows, when the file sets any. */
function propertiesText(m: PdfModel): string[] {
  const set = (
    [
      ["Title", m.meta.title],
      ["Author", m.meta.author],
      ["Subject", m.meta.subject],
      ["Keywords", m.meta.keywords],
    ] as const
  ).filter(([, v]) => v !== null && v.trim() !== "");
  return set.length === 0
    ? []
    : [`properties: ${set.map(([k, v]) => `${k} "${v ?? ""}"`).join(", ")}`];
}

/** A viewer's marks that lie over the page, loose: anyone can move or delete them. */
const LOOSE: ReadonlySet<string> = new Set(["shape", "ink", "stamp"]);

/** 1 KB is 1,000 bytes: "2.1 KB", "3.4 MB". */
function size(bytes: number): string {
  if (bytes >= 1_000_000) return `${(bytes / 1_000_000).toFixed(1)} MB`;
  return `${(bytes / 1000).toFixed(1)} KB`;
}

function scriptsText(m: PdfModel): string {
  const pageScripts = m.hidden.reduce(
    (n, h) => (h.fact === "script" && h.where === "page" ? n + h.count : n),
    0,
  );
  const s = m.scripts;
  // A field's keystroke and validation scripts go with its format, which the form view prints.
  const parts = [
    ...(s.document > 0 ? [plural(s.document, "document script")] : []),
    ...(s.formats > 0 ? [plural(s.formats, "field format")] : []),
    ...(s.calculations > 0 ? [plural(s.calculations, "calculation")] : []),
    ...(pageScripts > 0 ? [plural(pageScripts, "page or note script")] : []),
  ];
  return parts.length === 0 ? "no scripts" : `scripts: ${parts.join(", ")}, none run here`;
}

const PERMIT_WORDS: readonly (readonly [keyof PdfPermits, string])[] = [
  ["fill", "filling forms"],
  ["annotate", "adding notes"],
  ["assemble", "page changes"],
  ["modify", "text changes"],
];

/** "encrypted (AES-128); opens without a password; the file allows filling forms and adding notes". */
function encryptionText(e: PdfEncryption): string {
  const cipher =
    e.strings === "aes128" || e.streams === "aes128" ? "AES-128" : "no cipher on its text";
  const allows = PERMIT_WORDS.filter(([k]) => e.permits[k] || (k === "fill" && e.permits.annotate));
  const forbids = PERMIT_WORDS.filter(([k]) => !allows.some(([a]) => a === k));
  const said = (xs: typeof PERMIT_WORDS): string => xs.map(([, w]) => w).join(" and ");
  const permits = [
    ...(allows.length === 0 ? [] : [`the file allows ${said(allows)}`]),
    ...(forbids.length === 0 ? [] : [`forbids ${said(forbids)}`]),
  ].join(" and ");
  return `encrypted (${cipher}); opens without a password; ${permits}`;
}

/** "page 1 listed again, so a viewer counts 3 pages where these count each once": none where no page is. */
function againText({ pages, listedAgain }: PdfModel): string[] {
  if (listedAgain.length === 0) return [];
  const which = [...new Set(listedAgain)].sort((a, b) => a - b);
  const said = `${which.length === 1 ? "page" : "pages"} ${which.length === 1 ? "" : `${which.slice(0, -1).join(", ")} and `}${which.at(-1) ?? ""}`;
  return [
    `${said} listed again, so a viewer counts ${pages.length + listedAgain.length} pages, and each is counted once here`,
  ];
}

/**
 * `quoted`: false in a window that reads on `from` a unit, which counts the bookmarks and leaves out the properties
 * the read's first window quoted; a header repeated in every window would leave a small budget no room for one unit.
 */
export function alsoItems(m: PdfModel, quoted: boolean): string[] {
  const files = m.attachments.map((a) => `"${a.name}" (${size(a.bytes)})`).join(", ");
  const earlier = m.revisions.length - 1;
  return [
    counted(m.notes.filter((n) => !LOOSE.has(n.kind)).length, "note"),
    ...(m.notes.some((n) => LOOSE.has(n.kind))
      ? [
          `${plural(m.notes.filter((n) => LOOSE.has(n.kind)).length, "loose shape")} over the pages, which anyone can move or delete; what they cover stays in the file`,
        ]
      : []),
    bookmarksText(m.outline, quoted),
    ...(quoted ? propertiesText(m) : []),
    m.attachments.length === 0
      ? "no attachments"
      : `${plural(m.attachments.length, "attachment")} ${files}`,
    m.tags === null
      ? "not tagged"
      : `tagged, ${plural(m.tags.elements, "element")}${m.tags.lang === null ? "" : `, ${m.tags.lang}`}`,
    ...(m.encryption === null ? [] : [encryptionText(m.encryption)]),
    ...againText(m),
    scriptsText(m),
    ...(earlier > 0 ? [`${plural(earlier, "earlier revision")} inside the file`] : []),
    ...(m.xref.linearized ? ["linearized"] : []),
    ...(m.meta.pdfa === null ? [] : [`PDF/A-${m.meta.pdfa}`]),
    ...(m.meta.pdfua ? ["PDF/UA"] : []),
  ];
}
