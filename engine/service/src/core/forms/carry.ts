// A slide's or a layout's pieces carried into a new layout as they are written: each image they name related there too,
// their links, tags and joins to other pieces left out, since what those lead to stays behind, and every id made new.
import type { PartName } from "@agentic-office/types";
import type { PartPlan } from "../deck-write/parts.ts";
import { relationshipsOf, transitionalType } from "../opc/index.ts";
import { lastSegment } from "../sml/kept-kinds.ts";

/** What a piece may name that comes with it. */
const COMES: ReadonlySet<string> = new Set(["image", "hdphoto"]);
/** Elements that name what stays behind, or a piece by its old id. */
const STAYS = /<(\w+:)?(hlinkClick|hlinkHover|hlinkMouseOver|custDataLst|stCxn|endCxn|audioFile|videoFile)\b(?:[^>]*\/>|[^>]*>[\s\S]*?<\/\1\2>)/gu;

export class Carrier {
  private id = 1;
  private readonly ids = new Map<string, string>();
  private readonly plan: PartPlan;
  private readonly to: PartName;

  constructor(plan: PartPlan, to: PartName) {
    this.plan = plan;
    this.to = to;
  }

  /** The next shape id of the new layout. */
  next(): number {
    this.id += 1;
    return this.id;
  }

  /** Markup of `from` as it stands in the new layout. */
  carry(from: PartName, xml: string): string {
    const rels = relationshipsOf(this.plan.doc, from);
    return xml
      .replace(STAYS, "")
      .replace(/(<(?:\w+:)?cNvPr\b[^>]*?\sid=")\d+"/gu, (_, head: string) => `${head}${this.next()}"`)
      .replace(/\s(r:\w+)="([^"]*)"/gu, (_, name: string, id: string) => {
        const rel = rels.find((r) => r.id === id);
        if (rel === undefined || rel.part === null || !COMES.has(lastSegment(transitionalType(rel.type)))) return ` ${name}=""`;
        const key = rel.part;
        const made = this.ids.get(key) ?? this.plan.relate(this.to, rel.type, { part: rel.part });
        this.ids.set(key, made);
        return ` ${name}="${made}"`;
      });
  }
}
