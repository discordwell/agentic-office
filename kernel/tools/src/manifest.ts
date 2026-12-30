import type { Schema, ToolName } from "@agentic-office/tools-types";
import type { JobName, PathConstraint, ProcedureRef, Risk } from "./contract.ts";
import type { ToolDisplay } from "./display.ts";
// One declaration each: the types-only packages hold them, and the manifest's users import them from here too.
export type { JsonSchema } from "@agentic-office/ids";
export type { Schema, ToolName } from "@agentic-office/tools-types";
export { toJsonSchema } from "@agentic-office/tools-types";
export type FeatureId = string;

export interface ToolManifest<I = unknown, O = unknown> {
  readonly name: ToolName;
  /** "files_read": ^[a-zA-Z0-9_-]{1,64}$, valid for every model API. */
  readonly wireName: string;
  readonly cli: { readonly group: string; readonly command: string };
  /** Model-facing, at most 1,500 characters. Tool names in it are rendered for the surface. */
  readonly description: string;
  /** The wire schema: a flat object at the root, with no root combinator. */
  readonly input: Schema<I>;
  /** Validated in the host. Never sent to the model as an output schema. */
  readonly output: Schema<O>;
  readonly risk: Risk;
  readonly egress:
    | "none"
    | "ao"
    | { readonly connector: string }
    | { readonly hosts: readonly string[] };
  readonly returnsFacts: boolean;
  readonly owner: FeatureId;
  /** Path of the test that compares the description with what the handler serves. */
  readonly test: string;
  /** A task that drives this tool, or "" for none. */
  readonly evalFixture: string;

  /** The API procedure this tool wraps. Two manifests never wrap one procedure. */
  readonly procedure?: ProcedureRef;
  /** Job programs that run before an approval is offered, inherited from the procedure. */
  readonly approvalPreconditions?: readonly JobName[];
  readonly accessChange?: true;
  /** Arguments that need real values. */
  readonly realValueArgs?: readonly string[];
  readonly display?: ToolDisplay;
  /** A provider-defined tool type, such as "memory_20250818", sent in place of this manifest where a row accepts it. */
  readonly providerTool?: string;
  /** A runtime manifest from a DynamicToolSource, such as an MCP server's tool. Its results taint the Run. */
  readonly dynamic?: true;
  /**
   * Its results are written by outsiders, such as a web page, so each one that ran taints the Run, as every dynamic
   * tool's do.
   */
  readonly untrusted?: true;
  /** Any call under taint returns needs_approval, whatever policy maps. */
  readonly confirmUnderTaint?: true;
  /** Input fields that name files, and the root they must stay inside. */
  readonly paths?: PathConstraint;
}

export const WIRE_NAME: RegExp = /^[a-zA-Z0-9_-]{1,64}$/;

export function defineTool<I, O>(manifest: ToolManifest<I, O>): ToolManifest<I, O> {
  if (!WIRE_NAME.test(manifest.wireName))
    throw new Error(
      `tool ${manifest.name}: wire name ${manifest.wireName} is not valid for every vendor`,
    );
  return manifest;
}

export type Surface = "mcp" | "cli";

/** How a result or a description names a tool or a call the model should send. */
export interface CallRenderer {
  readonly surface: Surface;
  call(tool: ToolName, input: Readonly<Record<string, unknown>>): string;
  name(tool: ToolName): string;
  /** The prose with every tool name this renderer knows rendered by `name`. */
  names(prose: string): string;
}

/** Validates against the tool's input schema. */
export interface CorrectedCall {
  readonly tool: ToolName;
  readonly input: Readonly<Record<string, unknown>>;
}
