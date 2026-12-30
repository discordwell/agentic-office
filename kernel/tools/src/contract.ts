// The tool contract's types for a host that checks and records calls. manifest.ts holds what every tool host needs.
import type { Brand, JsonPointer } from "@agentic-office/ids";

export type { JsonPointer } from "@agentic-office/ids";
export type { JobName, JobPrograms, Risk } from "@agentic-office/tools-types";

export type ProcedureRef = Brand<string, "ProcedureRef">;

// Input fields that name files, and the one root they must stay inside. A host's check refuses a call whose path
// resolves outside it. A pointer's value is a path or an array of paths, and a "*"
// segment names every element of an array, as in "/changes/*/path".
export interface PathConstraint {
  readonly pointers: readonly JsonPointer[];
  readonly within: "/workspace";
}
