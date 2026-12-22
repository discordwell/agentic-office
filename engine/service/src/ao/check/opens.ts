// What in a Word file's package a program may stop at: a part named and not there, an id given twice, a marker opened and
// never closed; and, of any file, whether each part's XML reads. What the old file had wrong is its own.
import type { OpenDocument } from "@agentic-office/contracts";
import { packageParts, partXml, relationshipsOf, scan } from "../../core/index.ts";

const NAMES_NONE = /\.rels$|\[Content_Types\]\.xml$/iu;

/** Why the first part whose XML does not read does not; null where each does. Office itself writes a .vml that does not. */
export function unreadXml(doc: OpenDocument): string | null {
  for (const p of packageParts(doc)) {
    const read = p.xml === null || /\.vml$/iu.test(p.name) ? undefined : partXml(doc, p.name);
    if (read?.ok === false) return read.refusal.detail;
  }
  return null;
}

/** What is wrong with the package itself, in words. */
function packageFaults(doc: OpenDocument): string[] {
  const parts = packageParts(doc);
  const there = new Set(parts.map((p) => p.name.toLowerCase()));
  const s = scan(doc);
  const comments = [...(s.ids.get("comment") ?? [])].filter(([, n]) => n > 1);
  return [
    ...parts.flatMap((p) =>
      relationshipsOf(doc, p.name).flatMap((r) =>
        r.external || r.part === null || there.has(r.part.toLowerCase()) ? [] : [`${p.name} names ${r.part}, which is not in the file`],
      ),
    ),
    ...[...s.broken].map((k) => k.split("|")).map(([part, rel]) => `${part ?? ""} uses ${rel ?? ""}, which leads to no part`),
    ...[...s.unbound].map((part) => `${part} uses a name whose namespace it does not declare`),
    ...[...s.unclosed].map((k) => k.split("|")).map(([marker, id]) => `a ${(marker ?? "").replaceAll("_", " ")} (${id ?? ""}) is opened and never closed`),
    ...comments.map(([id]) => `two comments have the id ${id}`),
    ...parts.filter((p) => p.contentType === null && !NAMES_NONE.test(p.name)).map((p) => `[Content_Types].xml gives ${p.name} no type`),
  ];
}

/** What is wrong with the package now and was not in the old file; null for none known. */
export function newFaults(was: OpenDocument | null, now: OpenDocument): string[] {
  const had = new Set(was === null ? [] : packageFaults(was));
  return [...new Set(packageFaults(now))].filter((f) => !had.has(f));
}
