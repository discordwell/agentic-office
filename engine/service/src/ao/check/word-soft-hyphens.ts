// Soft hyphens that stand in a Word file's text as the character, U+00AD, as a script writes them or words from the web
// hold them. Word draws the character as a hyphen, in the middle of a line too; its own mark, which shows only where a
// line breaks there, is w:softHyphen.
import type { OpenDocument } from "@agentic-office/contracts";
import { packageParts, partXml } from "../../core/index.ts";

const STORY = /^\/word\/(?:document|header\d*|footer\d*|footnotes|endnotes)\.xml$/u;
const TEXT = /<w:t(?:\s[^>]*)?>([^<]*(?:\u00ad|&#173;|&#x0*ad;)[^<]*)<\/w:t>/giu;
const SIGN = /\u00ad|&#173;|&#x0*ad;/giu;

/** Each word that holds one, without it, in the order of the file. */
export function softHyphenated(doc: OpenDocument): string[] {
  return packageParts(doc).flatMap((p) => {
    const read = STORY.test(p.name) ? partXml(doc, p.name) : undefined;
    if (read?.ok !== true) return [];
    return [...read.xml.text.matchAll(TEXT)].flatMap(([, text = ""]) =>
      text.replace(SIGN, "\u00ad").split(/\s+/u).filter((w) => w.includes("\u00ad")).map((w) => w.replaceAll("\u00ad", "")));
  });
}
