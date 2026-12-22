// A Word file's main part as accepting every pending change, or rejecting every one, leaves it.
import { readFileSync } from "node:fs";
import {
  acceptRevisions,
  DEFAULT_LIMITS,
  mainDocumentPart,
  mintInitialAnchors,
  openPackage,
  partXml,
  rejectRevisions,
  revisionsOf,
} from "@agentic-office/service/core";

export function allDecided(file: string, how: "accept" | "reject"): string {
  const r = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!r.ok) throw new Error(r.refusal.detail);
  let k = 0;
  const entropy = {
    bytes: (n: number) => new Uint8Array(n).map((_, i) => (i === n - 1 ? ++k : 0)),
  };
  const state = { doc: r.doc, anchors: mintInitialAnchors(r.doc, entropy) };
  const keys = revisionsOf(r.doc).entries.map((e) => e.key);
  const { doc } = how === "accept" ? acceptRevisions(state, keys) : rejectRevisions(state, keys);
  const read = partXml(doc, mainDocumentPart(doc));
  return read?.ok === true ? read.xml.text : "";
}
