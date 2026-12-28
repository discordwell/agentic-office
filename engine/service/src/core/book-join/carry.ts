// A part of one package put into another with all it reaches: a chart with its colours, its styles and its pictures.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import type { PartPlan } from "../deck-write/parts.ts";
import { CONTENT_TYPES_PART, contentTypeOf, nextPartName, packagePart, partBytes, partXml, relationshipsOf, type ContentTypes } from "../opc/index.ts";
import { parseContentTypes } from "../opc/content-types.ts";

const NO_TYPES: ContentTypes = { defaults: new Map(), named: new Map() };
export function typesOf(doc: OpenDocument): ContentTypes {
  const xml = packagePart(doc, CONTENT_TYPES_PART)?.xml;
  const read = xml == null ? null : parseContentTypes(xml.tokens);
  return read?.ok === true ? read.types : NO_TYPES;
}

/** "/xl/charts/", "chart" and "xml" of "/xl/charts/chart12.xml". */
function pieces(part: PartName): readonly [string, string, string] {
  const m = /^(.*\/)([^/]*?)\d*\.([^./]+)$/u.exec(part);
  return [m?.[1] ?? "/xl/", m?.[2] || "part", m?.[3] ?? "xml"];
}

export class Carrier {
  readonly #plan: PartPlan;
  readonly #from: OpenDocument;
  readonly #types: ContentTypes;
  readonly #used: string[];

  /** `used`: the names of parts that the plan makes. */
  constructor(plan: PartPlan, from: OpenDocument, used: string[]) {
    [this.#plan, this.#from, this.#types, this.#used] = [plan, from, typesOf(from), used];
  }

  /** The name the part has there; `text`: what it says there, where that is not what it says here. */
  part(part: PartName, text?: (part: PartName) => string | null): PartName {
    const seen = new Map<PartName, PartName>();
    const put = (one: PartName): PartName => {
      const had = seen.get(one);
      if (had !== undefined) return had;
      const name = nextPartName(this.#plan.doc, ...pieces(one), this.#used);
      this.#used.push(name);
      seen.set(one, name);
      const type = contentTypeOf(this.#types, one);
      const said = text?.(one) ?? null;
      const bytes = partBytes(this.#from, one);
      if (said !== null) this.#plan.add(name, said, type);
      else if (bytes?.ok === true) this.#plan.copy(name, bytes.bytes, type);
      for (const r of relationshipsOf(this.#from, one))
        if (r.external || r.part === null) this.#plan.relate(name, r.type, { url: r.target }, r.id);
        else if (packagePart(this.#from, r.part) !== undefined) this.#plan.relate(name, r.type, { part: put(r.part) }, r.id);
      return name;
    };
    return put(part);
  }

  source(part: PartName): string | null {
    const read = partXml(this.#from, part);
    return read?.ok === true ? read.xml.tokens.source : null;
  }
}
