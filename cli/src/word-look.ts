// The two looks of a Word file: its pending changes as markup, or the document as it reads once they are accepted.
// LibreOffice draws a .docx as its settings part's w:revisionView asks: every kind of change shown, or none shown,
// which leaves the deletions out and the insertions in. So a look is that one setting, written through the core's
// package writer. The clean one also leaves out the comments Accept takes away (withoutTaken); the file is otherwise
// as it was. ao look draws the clean one.
import type { OpenDocument } from "@agentic-office/contracts";
import {
  attr,
  DEFAULT_LIMITS,
  elementRange,
  freeName,
  mainDocumentPart,
  nameElements,
  openPackage,
  partXml,
  registryEdits,
  relationshipsOf,
  relTypeIs,
  replaceParts,
  savePackage,
  spliceXml,
  XML_DECLARATION,
  type PartEdit,
  type XmlSplice,
  type XmlTokens,
} from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";

/** markup: every pending change shown and comments in the margin; clean: the changes accepted. */
export type Look = "markup" | "clean";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const SETTINGS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings";
const SETTINGS_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml";
const STORIES = ["header", "footer", "footnotes", "endnotes"] as const;
const DELETING = new Set(["w:del", "w:moveFrom"]);
const MARKS = new Set(["w:commentRangeStart", "w:commentRangeEnd", "w:commentReference"]);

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

/** The parts beside the main one that hold comment marks: its headers, footers and notes. */
const stories = (doc: OpenDocument, main: PartName): PartName[] =>
  relationshipsOf(doc, main).flatMap((r) =>
    r.part !== null && !r.external && STORIES.some((k) => relTypeIs(r.type, k)) ? [r.part] : [],
  );

/**
 * A part's text without the marks of each comment whose reference a deletion holds, or null for none. Accept takes
 * such a comment away, as Word does. LibreOffice reads its whole range as deleted, so a kept word the range takes
 * in would be missing from the clean look.
 */
function withoutTaken(t: XmlTokens): string | null {
  const n = nameElements(t);
  const deleted = (i: number): boolean => {
    for (let e = t.parent[i] ?? -1; e !== -1; e = t.parent[e] ?? -1)
      if (DELETING.has(n.name[e] ?? "")) return true;
    return false;
  };
  const taken = new Set<string>();
  for (let i = 0; i < t.count; i++)
    if (n.name[i] === "w:commentReference" && deleted(i)) taken.add(attr(n, i, "w", "id") ?? "");
  if (taken.size === 0) return null;
  const splices: XmlSplice[] = [];
  for (let i = 0; i < t.count; i++)
    if (MARKS.has(n.name[i] ?? "") && taken.has(attr(n, i, "w", "id") ?? ""))
      splices.push({ ...elementRange(t, i), text: "" });
  return spliceXml(t.source, splices);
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
  if (look === "clean")
    for (const part of [main, ...stories(doc, main)]) {
      const read = partXml(doc, part);
      const text = read?.ok === true ? withoutTaken(read.xml.tokens) : null;
      if (text !== null) edits.push({ part, text });
    }
  const written = replaceParts(doc, edits);
  return written.ok
    ? savePackage(written.doc)
    : `the look cannot be written: ${written.refusal.detail}`;
}
