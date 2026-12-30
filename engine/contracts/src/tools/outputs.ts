// What Word's reads return. The folder renders them.
import type { SourceAnchor } from "@agentic-office/tools";
import type { Projection } from "../projection.ts";
export interface ReadOutput {
  readonly projection: Projection;
  readonly sources: readonly SourceAnchor[];
}
