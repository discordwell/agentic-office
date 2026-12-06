// The tool contract's types for a host that checks and records calls. manifest.ts holds what every tool host needs.
import type { Brand, CallId, JsonPointer, RunId } from "@agentic-office/ids";
import type { ToolName } from "@agentic-office/tools-types";

export type { JsonPointer, RunId } from "@agentic-office/ids";
export type { JobName, JobPrograms, RegisteredTool, Risk, Tools } from "@agentic-office/tools-types";

export type ProcedureRef = Brand<string, "ProcedureRef">;

// Input fields that name files, and the one root they must stay inside. A host's check refuses a call whose path
// resolves outside it (pathFacts in paths.ts). A pointer's value is a path or an array of paths, and a "*"
// segment names every element of an array, as in "/changes/*/path".
export interface PathConstraint {
  readonly pointers: readonly JsonPointer[];
  readonly within: "/workspace";
}

/**
 * Where a Run's untrusted content came from. tool_result: a manifest with `untrusted` or `dynamic` (every MCP
 * result). link: a message pre-filled from a link. parent: the Run that started this one was tainted.
 * child_report: the Run read the report of a tainted child.
 */
export type TaintSource =
  | { readonly kind: "tool_result"; readonly tool: ToolName; readonly call: CallId }
  | { readonly kind: "link" }
  | { readonly kind: "parent"; readonly runId: RunId }
  | { readonly kind: "child_report"; readonly runId: RunId };

/**
 * A Run's taint, with the first source that tainted it. It never clears within a Run. A host derives it and passes
 * it to each handler; under it, a consequential write returns needs_approval.
 */
export type Taint =
  | { readonly tainted: false }
  | { readonly tainted: true; readonly source: TaintSource };

/** The session's permission mode, an input to a host's check that can only add `needs_approval`. */
export type PermissionMode = "agency_default" | "ask_before_changes";

/** A uuidv7 a host mints when it records an anchor. */
export type SourceAnchorId = Brand<string, "SourceAnchorId">;

/** The model call that asked for a tool call, so a feature records provenance without asking the Run. */
export interface ModelCallRef {
  readonly catalogRowId: string;
  readonly servedModelId: string;
}
