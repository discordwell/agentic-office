// The socket wire protocol's names and schemas. Browser code reaches them through the index, so this file imports no
// Node built-in.
import { z } from "zod";
import type { CallId } from "@agentic-office/ids";
import type { Schema, Surface, ToolResult } from "./manifest.ts";
import { CallIdSchema, SurfaceSchema, ToolResultSchema } from "./schema.ts";

/** The client mints `call`. */
export interface WireRequest {
  readonly v: 1;
  readonly call: CallId;
  readonly wire: string;
  readonly input: unknown;
  readonly surface: Surface;
  /** The client passes a result's images to the model. */
  readonly images?: true;
}
export type WireResponse =
  | { readonly ok: true; readonly result: ToolResult<unknown> }
  | { readonly ok: false; readonly fault: string };
/** Sent by a client that gave the model an UNKNOWN, so the host's trace records what the model saw. */
export interface WireNotice {
  readonly v: 1;
  readonly notice: "client.unknown";
  readonly call: CallId;
  readonly cause: Unknown["cause"];
}

/** The transport's outcome. It holds only what the client knows: no key, no draft. */
export interface Unknown {
  readonly outcome: "unknown";
  readonly call: CallId;
  readonly cause: "response_lost" | "timeout" | "host_unreachable";
  readonly resolve: { readonly how: "repeat_same_call" };
}

/** The host answered that its handler failed. The CLI exits 1 on it. */
export class HostFault extends Error {
  readonly call: CallId;
  constructor(call: CallId, fault: string) {
    super(fault);
    this.name = "HostFault";
    this.call = call;
  }
}

export const UnknownCauseSchema: Schema<Unknown["cause"]> = z.enum([
  "response_lost",
  "timeout",
  "host_unreachable",
]);
export const WireRequestSchema: Schema<WireRequest> = z.strictObject({
  v: z.literal(1),
  call: CallIdSchema,
  wire: z.string(),
  input: z.unknown(),
  surface: SurfaceSchema,
  images: z.exactOptional(z.literal(true)),
});
export const WireResponseSchema: Schema<WireResponse> = z.union([
  z.strictObject({ ok: z.literal(true), result: ToolResultSchema }),
  z.strictObject({ ok: z.literal(false), fault: z.string() }),
]);
export const UnknownSchema: Schema<Unknown> = z.strictObject({
  outcome: z.literal("unknown"),
  call: CallIdSchema,
  cause: UnknownCauseSchema,
  resolve: z.strictObject({ how: z.literal("repeat_same_call") }),
});
export const WireNoticeSchema: Schema<WireNotice> = z.strictObject({
  v: z.literal(1),
  notice: z.literal("client.unknown"),
  call: CallIdSchema,
  cause: UnknownCauseSchema,
});
