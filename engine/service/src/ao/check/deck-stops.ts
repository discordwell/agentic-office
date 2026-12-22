// What PowerPoint stops at in a deck whose parts all read well one by one: a table's row with more or fewer cells than its
// grid has columns, a layout that leads to no master, and an id that two masters or layouts share or that none may have.
import type { OpenDocument } from "@agentic-office/contracts";
import { attribute, childElements, isElement, localName, packageParts, relationshipsOf, tagName, type XmlTokens } from "../../core/index.ts";
import { pieceRound, rootOf } from "../../core/schema/index.ts";

const kids = (t: XmlTokens, i: number, name: string): number[] => childElements(t, i).filter((k) => localName(tagName(t, k)) === name);

/** The rows of a part's tables that hold more or fewer cells than the table's grid has columns. */
function* uneven(part: string, t: XmlTokens): Generator<string> {
  for (let i = 0; i < t.count; i++) {
    if (!isElement(t, i) || localName(tagName(t, i)) !== "tbl") continue;
    const columns = kids(t, i, "tblGrid").flatMap((g) => kids(t, g, "gridCol")).length;
    const name = pieceRound(t, i);
    for (const [k, row] of kids(t, i, "tr").entries()) {
      const cells = kids(t, row, "tc").length;
      if (columns > 0 && cells !== columns) yield `${part}: row ${k + 1} of the table${name === null ? "" : ` "${name}"`} holds ${cells} ${cells === 1 ? "cell" : "cells"}, and its grid has ${columns} ${columns === 1 ? "column" : "columns"}`;
    }
  }
}

/** The lowest id a master or a layout has (ECMA-376 Part 1, 19.7.12 and 19.7.13). */
const LOWEST = 2 ** 31;

/** The ids of the presentation's masters and of each master's layouts, with the part that lists each. */
const listedIds = (part: string, t: XmlTokens): { readonly part: string; readonly id: string }[] =>
  childElements(t, t.root)
    .filter((l) => /^(?:sldMasterIdLst|sldLayoutIdLst)$/u.test(localName(tagName(t, l))))
    .flatMap((l) => childElements(t, l).flatMap((e) => [{ part, id: attribute(t, e, "id") ?? "" }].filter((x) => x.id !== "")));

function* badIds(ids: readonly { readonly part: string; readonly id: string }[]): Generator<string> {
  const seen = new Map<string, string>();
  for (const { part, id } of ids) {
    const first = seen.get(id);
    if (first !== undefined) yield `${part}: a master or a layout has the id ${id}, which another in ${first === part ? "it" : first} has`;
    else if (Number(id) < LOWEST) yield `${part}: a master or a layout has the id ${id}, and the lowest there is is ${LOWEST}`;
    seen.set(id, first ?? part);
  }
}

export function deckStops(doc: OpenDocument): string[] {
  const parts = packageParts(doc).flatMap(({ name, xml }) => (xml === null ? [] : [{ name, t: xml.tokens, root: rootOf(xml.tokens) }]));
  const masters = new Set(parts.filter((p) => p.root === "p:sldMaster").map((p) => p.name.toLowerCase()));
  return [
    ...parts.filter((p) => /^p:sld(?:Layout|Master)?$/u.test(p.root ?? "")).flatMap((p) => [...uneven(p.name, p.t)]),
    ...parts.filter((p) => p.root === "p:sldLayout" && !relationshipsOf(doc, p.name).some((r) => r.part !== null && masters.has(r.part.toLowerCase()))).map((p) => `${p.name} leads to no slide master`),
    ...badIds(parts.filter((p) => p.root === "p:presentation" || p.root === "p:sldMaster").flatMap((p) => listedIds(p.name, p.t))),
  ];
}
