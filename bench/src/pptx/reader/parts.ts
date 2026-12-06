// Every part of the archive, paired with the relationships that reach it from every source, so a kept part (a chart,
// a picture, an embedded workbook) is known by what relates to it, never by its path. An XML part's facts hash is
// over what it says, not how it is spelled: canonical JSON of its names, attributes and text, relationship ids left
// out, and for a chart its c:numCache and c:strCache too, which a consumer rebuilds from the workbook.
import { sha256 } from "../../reference/ooxml.ts";
import type { XElement } from "../../reference/xml.ts";
import type { DeckPart } from "./model.ts";
import type { DeckPackage } from "./package.ts";
import { canon, NS } from "./xml.ts";

/** The part a .rels part describes: "ppt/slides/_rels/slide1.xml.rels" is "ppt/slides/slide1.xml"; "" is the root. */
export function relsSource(name: string): string | null {
  const m = /^(.*?)_rels\/([^/]*)\.rels$/i.exec(name);
  return m === null ? null : `${m[1] ?? ""}${m[2] ?? ""}`;
}

const CACHES = new Set(["numCache", "strCache"]);

function facts(el: XElement): unknown {
  const attrs = Object.fromEntries(
    el.attrs
      .filter(
        (a) => a.uri !== NS.r && a.uri !== "http://www.w3.org/2000/xmlns/" && a.name !== "xmlns",
      )
      .map((a) => [`${a.uri}|${a.local}`, a.value]),
  );
  const kids = el.children.flatMap((c) =>
    c.kind === "text"
      ? c.text.trim() === ""
        ? []
        : [c.text]
      : c.uri === NS.c && CACHES.has(c.local)
        ? []
        : [facts(c)],
  );
  return { n: `${el.uri}|${el.local}`, a: attrs, c: kids };
}

function factsHash(pkg: DeckPackage, name: string, contentType: string | null): string {
  if (contentType === null || !/xml/i.test(contentType)) return pkg.hash(name);
  try {
    const root = pkg.xml(name)?.doc.root;
    return root === undefined ? pkg.hash(name) : sha256(canon(facts(root)));
  } catch {
    return pkg.hash(name);
  }
}

export function readParts(pkg: DeckPackage): DeckPart[] {
  const names = [...new Set(pkg.entries.map((e) => e.name))];
  const reach = new Map<string, { types: Set<string>; sources: Set<string> }>();
  for (const name of names) {
    const source = relsSource(name);
    if (source === null) continue;
    for (const rel of pkg.rels(source)) {
      if (rel.part === null) continue;
      const key = rel.part.toLowerCase();
      const hit = reach.get(key) ?? { types: new Set<string>(), sources: new Set<string>() };
      hit.types.add(rel.type);
      hit.sources.add(source);
      reach.set(key, hit);
    }
  }
  return names.map((name) => {
    const hit = reach.get(name.toLowerCase());
    const contentType = pkg.contentType(name);
    const types = [...(hit?.types ?? [])].sort();
    const kept = types.length > 0 && !name.toLowerCase().endsWith(".rels");
    return {
      name,
      contentType,
      types,
      sources: [...(hit?.sources ?? [])].sort(),
      sha256: pkg.hash(name),
      facts: kept ? factsHash(pkg, name, contentType) : pkg.hash(name),
    };
  });
}
