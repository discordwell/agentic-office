// An OpenDocument file's parts: a ZIP whose content.xml holds what it says and styles.xml its headers and footers.
import { DEFAULT_LIMITS } from "../../core/opc/index.ts";
import { entryBytes } from "../../core/opc/inflate.ts";
import { readZip } from "../../core/opc/zip-read.ts";
import { decodeUtf8, workMeter } from "../../core/xml/index.ts";
import type { OldRead } from "./types.ts";

export interface OdfParts {
  readonly content: string;
  readonly styles: string;
  readonly macros: boolean;
}

export type OdfOpened =
  | { readonly ok: true; readonly parts: OdfParts }
  | { readonly ok: false; readonly read: Exclude<OldRead<never>, { readonly kind: "read" }> };

/** Holds no words a reader sees in the file: a comment's author and time, a form, a picture's title. */
export const UNSHOWN: readonly string[] = [
  "dc:creator",
  "dc:date",
  "meta:creator-initials",
  "loext:sender-initials",
  "office:forms",
  "office:binary-data",
  "svg:title",
  "svg:desc",
];
/** A picture's address that is a link to a file elsewhere, none of the file's own parts. */
export const isElsewhere = (href: string | undefined): boolean => /^[a-z][a-z0-9+.-]+:/iu.test(href ?? "");

/** LibreOffice keeps a file's macros under Basic/ or Scripts/, each library beside a list of what it holds. */
const MACRO = /^(?:Basic\/[^/]+\/(?!script-lb\.xml$)|Scripts\/.*\.)/u;

export function odfParts(bytes: Uint8Array): OdfOpened {
  const meter = workMeter();
  const zip = readZip(bytes, DEFAULT_LIMITS, meter);
  if (!zip.ok) return { ok: false, read: { kind: "unread", why: zip.refusal.detail } };
  const part = (name: string): string | null => {
    const entry = zip.archive.entries.find((e) => e.name === name);
    const read = entry === undefined ? null : entryBytes(entry, DEFAULT_LIMITS, meter);
    return read?.ok === true ? decodeUtf8(read.bytes) : null;
  };
  if (/<manifest:encryption-data\b/u.test(part("META-INF/manifest.xml") ?? "")) return { ok: false, read: { kind: "locked" } };
  const content = part("content.xml");
  if (content === null) return { ok: false, read: { kind: "unread", why: "it holds no content.xml that reads" } };
  return {
    ok: true,
    parts: { content, styles: part("styles.xml") ?? "", macros: zip.archive.entries.some((e) => MACRO.test(e.name)) },
  };
}
