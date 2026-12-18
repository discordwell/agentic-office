// A copy's moves as ao's registry reads them (revisions/registry/walk.ts): the name of the move each moved-from and
// moved-to revision of its body is half of, by w:id, and the name of the move each of its range marks bounds, so the
// bring writes a move whole, both halves and their ranges, or leaves it out whole.
import type { OpenDocument } from "@agentic-office/contracts";
import { mainDocumentPart } from "../opc/index.ts";
import { revisionsOf } from "../revisions/registry/index.ts";
import { attr, type Named } from "../wml/names.ts";
import { TOKEN } from "../xml/index.ts";
import type { MoveOf } from "./changes.ts";

export interface Moves {
  readonly of: MoveOf;
  /** The move a range mark of the copy bounds, from its XML: a start's own name, an end's start's. */
  readonly ranged: (xml: string) => string | null;
}

const RANGE = /^<w:move(From|To)Range(Start|End)\b/u;
const attrOf = (xml: string, name: string): string =>
  new RegExp(`\\s${name}=(["'])([^"']*)\\1`, "u").exec(xml)?.[2] ?? "";

export function movesOf(doc: OpenDocument, n: Named): Moves {
  const part = mainDocumentPart(doc);
  const byId = new Map<string, string>();
  for (const e of revisionsOf(doc).entries)
    if (e.kind === "move" && e.part === part)
      for (const f of e.elements) if (f.moveName !== null) byId.set(f.id, f.moveName);
  const starts = new Map<string, string>();
  for (let i = 0; i < n.t.count; i++) {
    const side = /^w:move(From|To)RangeStart$/u.exec(n.name[i] ?? "")?.[1];
    if (side !== undefined && n.t.kind[i] !== TOKEN.end)
      starts.set(`${side}|${attr(n, i, "w", "id") ?? ""}`, attr(n, i, "w", "name") ?? "");
  }
  return {
    of: (id) => byId.get(id.trim()) ?? null,
    ranged: (xml) => {
      const m = RANGE.exec(xml);
      if (m === null) return null;
      return m[2] === "Start"
        ? attrOf(xml, "w:name")
        : (starts.get(`${m[1] ?? ""}|${attrOf(xml, "w:id")}`) ?? null);
    },
  };
}
