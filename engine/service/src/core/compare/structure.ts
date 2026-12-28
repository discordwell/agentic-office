// Differences of the package that no block shows: style and numbering definitions, the body's last section's
// properties, and parts one version has and the other lacks. None has a revision form a redline can write: Word
// "cannot represent" a style's insertion as a revision, so each is listed for the reader.
import type { Unwritable } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { mainDocumentPart, packagePart, packageParts } from "../opc/index.ts";
import type { OpenDocument } from "@agentic-office/contracts";
import { attr, child, children, nameElements, type Named } from "../wml/index.ts";
import { canonical } from "./format.ts";
import type { Side } from "./sides.ts";

function named(doc: OpenDocument, part: PartName | string): Named | null {
  const xml = packagePart(doc, part)?.xml;
  return xml === null || xml === undefined ? null : nameElements(xml.tokens);
}

function rootOf(n: Named): number {
  for (let i = 0; i < n.t.count; i++) if (n.name[i] !== "") return i;
  return -1;
}

const DEFINED = new WeakMap<Named, ReadonlyMap<string, string>>();

/** The definitions of a part's root, by key: each element of `kinds`, keyed by its id attribute; a part has one kind of kinds. */
function definitions(
  n: Named | null,
  kinds: Readonly<Record<string, string>>,
): ReadonlyMap<string, string> {
  const defined = (n === null ? undefined : DEFINED.get(n)) ?? definedIn(n, kinds);
  if (n !== null) DEFINED.set(n, defined);
  return defined;
}

function definedIn(
  n: Named | null,
  kinds: Readonly<Record<string, string>>,
): Map<string, string> {
  const out = new Map<string, string>();
  if (n === null) return out;
  for (const c of children(n, rootOf(n))) {
    const name = n.name[c] ?? "";
    const idAttr = kinds[name];
    if (idAttr === undefined) continue;
    const id = idAttr === "" ? "" : (attr(n, c, "w", idAttr) ?? "");
    out.set(`${name}#${id}`, canonical(n, c));
  }
  return out;
}

function differing(
  before: ReadonlyMap<string, string>,
  after: ReadonlyMap<string, string>,
): { key: string; how: "added" | "removed" | "changed" }[] {
  const out: { key: string; how: "added" | "removed" | "changed" }[] = [];
  if (before === after) return out;
  for (const [key, def] of before) {
    const now = after.get(key);
    if (now === undefined) out.push({ key, how: "removed" });
    else if (now !== def) out.push({ key, how: "changed" });
  }
  for (const key of after.keys()) if (!before.has(key)) out.push({ key, how: "added" });
  return out;
}

const STYLES: Readonly<Record<string, string>> = {
  "w:style": "styleId",
  "w:docDefaults": "",
  "w:latentStyles": "",
};
const NUMBERING: Readonly<Record<string, string>> = {
  "w:abstractNum": "abstractNumId",
  "w:num": "numId",
};

function partFor(doc: OpenDocument, contentType: string): PartName | null {
  return packageParts(doc).find((p) => p.contentType?.endsWith(contentType) === true)?.name ?? null;
}

function definitionDiffs(a: Side, b: Side): Unwritable[] {
  const out: Unwritable[] = [];
  const kinds = [
    ["styles+xml", STYLES, "style_definition"],
    ["numbering+xml", NUMBERING, "numbering_definition"],
  ] as const;
  for (const [type, table, kind] of kinds) {
    const pa = partFor(a.doc, type);
    const pb = partFor(b.doc, type);
    const [na, nb] = [pa === null ? null : named(a.doc, pa), pb === null ? null : named(b.doc, pb)];
    if (na === nb) continue;
    const [defsA, defsB] = [definitions(na, table), definitions(nb, table)];
    for (const d of differing(defsA, defsB)) {
      const [element, id] = d.key.split("#");
      out.push({
        kind,
        scope: null,
        before: null,
        after: null,
        part: pb ?? pa,
        detail: `${element ?? ""}${id === "" || id === undefined ? "" : ` ${id}`} ${d.how}`,
      });
    }
  }
  return out;
}

/** The body's own w:sectPr, the last section's properties, read from the body story's markup. */
function lastSection(side: Side): string {
  const n = side.stories.find((s) => s.scope === "body")?.story.named;
  if (n === undefined) return "";
  const body = child(n, rootOf(n), "w:body");
  return body < 0 ? "" : canonical(n, child(n, body, "w:sectPr"));
}

/** Parts that hold a block or a definition, a relationship or a content type, or what every save rewrites. */
function compared(name: string, a: Side, b: Side): boolean {
  if (
    /(^|\/)_rels\/|\[Content_Types\]\.xml$|^\/(?:docProps|package\/services\/metadata)\/|\/settings\.xml$|\/webSettings\.xml$/u.test(
      name,
    )
  )
    return true;
  return [...a.stories, ...b.stories].some((s) => s.story.part === name);
}

export function structureDiffs(a: Side, b: Side): Unwritable[] {
  const out = definitionDiffs(a, b);
  if (lastSection(a) !== lastSection(b))
    out.push({
      kind: "section",
      scope: "body",
      before: null,
      after: null,
      part: mainDocumentPart(b.doc),
      detail: "the last section's properties differ",
    });
  const namesA = new Set(packageParts(a.doc).map((p) => p.name));
  const namesB = new Set(packageParts(b.doc).map((p) => p.name));
  const styled = new Set([
    partFor(a.doc, "styles+xml"),
    partFor(a.doc, "numbering+xml"),
    partFor(b.doc, "styles+xml"),
    partFor(b.doc, "numbering+xml"),
  ]);
  for (const name of [...namesB].filter((x) => !namesA.has(x)))
    if (!compared(name, a, b) && !styled.has(name))
      out.push({
        kind: "needs_part",
        scope: null,
        before: null,
        after: null,
        part: name,
        detail: "a part the earlier version lacks",
      });
  for (const name of [...namesA].filter((x) => !namesB.has(x)))
    if (!compared(name, a, b) && !styled.has(name))
      out.push({
        kind: "needs_part",
        scope: null,
        before: null,
        after: null,
        part: name,
        detail: "a part the later version lacks",
      });
  return out;
}
