// The two looks of a Word file: its pending changes as markup, or the document as it reads once they are accepted.
// LibreOffice draws a .docx as its settings part's w:revisionView asks: every kind of change shown, or none shown,
// which leaves the deletions out and the insertions in. So a look is that one setting, written through the core's
// package writer; the file is otherwise as it was. ao look draws the clean one.
import {
  DEFAULT_LIMITS,
  freeName,
  mainDocumentPart,
  openPackage,
  partXml,
  registryEdits,
  relationshipsOf,
  replaceParts,
  savePackage,
  XML_DECLARATION,
  type PartEdit,
} from "@agentic-office/service/core";

/** markup: every pending change shown and comments in the margin; clean: the changes accepted. */
export type Look = "markup" | "clean";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const SETTINGS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings";
const SETTINGS_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml";

/** The look's w:revisionView. Under a default namespace the attributes still need a prefix, so one is declared. */
const view = (prefix: string, look: Look): string => {
  const on = look === "markup" ? "1" : "0";
  const a = prefix === "" ? "w" : prefix;
  const el = prefix === "" ? `revisionView xmlns:w="${W}"` : `${prefix}:revisionView`;
  return `<${el} ${a}:markup="${on}" ${a}:insDel="${on}" ${a}:formatting="${on}"/>`;
};

/** The settings part's text with its revisionView replaced by the look's, placed first under the root: only
 * LibreOffice reads this copy, and it takes the element in any place. */
function withView(text: string, look: Look): string {
  const prefix = new RegExp(`xmlns(?::([\\w.-]+))?="${W}"`, "u").exec(text)?.[1] ?? "";
  const p = prefix === "" ? "" : `${prefix}:`;
  const cut = text.replaceAll(
    new RegExp(`<${p}revisionView\\b[^>]*?(?:/>|>[\\s\\S]*?</${p}revisionView>)`, "gu"),
    "",
  );
  const root = new RegExp(`<${p}settings\\b[^>]*?(/?)>`, "u").exec(cut);
  if (root === null) return cut;
  const at = root.index + root[0].length;
  return root[1] === "/"
    ? `${cut.slice(0, root.index)}${root[0].slice(0, -2)}>${view(prefix, look)}</${p}settings>${cut.slice(at)}`
    : `${cut.slice(0, at)}${view(prefix, look)}${cut.slice(at)}`;
}

/** The file set to draw in the look, or why it cannot be: a package the core cannot open or write. */
export function wordLook(bytes: Uint8Array, look: Look): Uint8Array | string {
  const opened = openPackage(bytes, DEFAULT_LIMITS);
  if (!opened.ok) return `the package does not open: ${opened.refusal.detail}`;
  const doc = opened.doc;
  const main = mainDocumentPart(doc);
  const settings = relationshipsOf(doc, main).find(
    (r) => r.type === SETTINGS_REL && !r.external && r.part !== null,
  )?.part;
  let edits: PartEdit[];
  if (settings === undefined || settings === null) {
    const name = freeName(doc, main.slice(0, main.lastIndexOf("/") + 1), "settings");
    const reg = registryEdits(doc, [
      { source: main, fresh: [{ name, rel: SETTINGS_REL, type: SETTINGS_TYPE }] },
    ]);
    const text = `${XML_DECLARATION}<w:settings xmlns:w="${W}">${view("w", look)}</w:settings>`;
    edits = [...reg.edits, { part: name, text }];
  } else {
    const read = partXml(doc, settings);
    if (read === undefined || !read.ok) return `${settings} cannot be read`;
    edits = [{ part: settings, text: withView(read.xml.text, look) }];
  }
  const written = replaceParts(doc, edits);
  return written.ok
    ? savePackage(written.doc)
    : `the look cannot be written: ${written.refusal.detail}`;
}
