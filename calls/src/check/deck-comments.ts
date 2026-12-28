// The people whom a deck lists for their comments, whether these still stand or not: in the list that PowerPoint keeps
// now (p188:authorLst) and in the one that it kept before (p:cmAuthorLst).
import type { OpenDocument } from "@agentic-office/contracts";
import { decodeAttribute, packageParts } from "@agentic-office/service/core";

const AUTHORS = /\/(?:commentAuthors|authors)\d*\.xml$/u;
export const commentAuthors = (doc: OpenDocument): string[] => [
  ...new Set(packageParts(doc).flatMap(({ name, xml }) => (AUTHORS.test(name) ? [...(xml?.text ?? "").matchAll(/<\w+:(?:cmAuthor|author)\b[^>]*?\bname="([^"]*)"/gu)].map((m) => decodeAttribute(m[1] ?? "")) : [])).filter((x) => x !== "")),
];
