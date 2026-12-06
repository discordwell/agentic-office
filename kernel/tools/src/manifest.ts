import type { ToolActor, CallId, Clock, Id, SessionId, Sha256, TurnId } from "@agentic-office/ids";
import type { Schema, ToolName } from "@agentic-office/tools-types";
import type { Deadline } from "./deadline.ts";
import type {
  JobName,
  ModelCallRef,
  PathConstraint,
  PermissionMode,
  ProcedureRef,
  Risk,
  RunId,
  Taint,
} from "./contract.ts";
import type { ToolDisplay } from "./display.ts";
import type { Effect, EffectReceipt } from "./effect.ts";
import type { Spawned, ToolUsage } from "./result.ts";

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

export interface ToolCallContext {
  readonly session: SessionId;
  readonly turn: TurnId;
  readonly call: CallId;
  readonly actor: ToolActor;
  readonly clock: Clock;
  readonly deadline: Deadline;
  readonly surface: Surface;
  readonly render: CallRenderer;
  /** Absent: text only. */
  readonly images?: true;

  readonly runId?: RunId;
  /** The model call that asked for this call. */
  readonly modelCall?: ModelCallRef;
  readonly taint?: Taint;
  /** The code revision the Run executes, for provenance. */
  readonly codeRevision?: string;
  /** Aborts when the Run is stopped. A handler that can stop early listens. */
  readonly signal?: AbortSignal;
  readonly effect?: Effect;
  /** The digest of the call's parsed input, which an approval binds. */
  readonly inputDigest?: Sha256;
  /** The session's permission mode when the call was checked. */
  readonly permissionMode?: PermissionMode;
  /** The approval the call used. Absent when none was used, such as under a session allowance. */
  readonly approval?: CallApproval;
}

/**
 * The approval a call used, from check's answer after the grant: a replay gets the answer it journaled, so a handler
 * compares what it reads now with what was approved.
 */
export interface CallApproval {
  readonly approvalId: Id<"approval">;
  /** The call's destination, which the used approval bound. */
  readonly destination?: string;
  /** The version of the resource the call writes, which the used approval bound. */
  readonly resourceVersion?: string;
}

/** A picture that goes to the model after the text, where the client carries images (ToolCallContext.images). */
export interface ToolImage {
  readonly mime: "image/png";
  /** Base64. */
  readonly data: string;
}

/** `text` is rendered from `output` by one renderer. Exit: 0 applied or read, 3 refused, 4 unknown. */
export interface ToolResult<O> {
  readonly output: O;
  readonly text: string;
  readonly exit: 0 | 3 | 4;
  /** Only for a call whose context has `images`. */
  readonly images?: readonly ToolImage[];
  readonly usage?: ToolUsage;
  /** The receipt of the external effect this call sent through ToolCallContext.effect. */
  readonly receipt?: EffectReceipt;
  /** A session this call started. */
  readonly spawned?: Spawned;
  /**
   * This result's content came from outside the Run's principal, such as another person's file: it taints the Run
   * like an untrusted tool's result. A tool whose every result is untrusted says so in its manifest instead.
   */
  readonly untrusted?: true;
}

export type ToolHandler<I, O> = (input: I, ctx: ToolCallContext) => Promise<ToolResult<O>>;

/** Validates against the tool's input schema. */
export interface CorrectedCall {
  readonly tool: ToolName;
  readonly input: Readonly<Record<string, unknown>>;
}
