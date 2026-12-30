// The socket wire protocol's names and schemas. Browser code reaches them through the index, so this file imports no
// Node built-in.
import { z } from "zod";
import type { CallId } from "@agentic-office/ids";
import type { Schema } from "./manifest.ts";
import { CallIdSchema } from "./schema.ts";

/** The transport's outcome. It holds only what the client knows: no key, no draft. */
export interface Unknown {
  readonly outcome: "unknown";
  readonly call: CallId;
  readonly cause: "response_lost" | "timeout" | "host_unreachable";
  readonly resolve: { readonly how: "repeat_same_call" };
}

export const UnknownCauseSchema: Schema<Unknown["cause"]> = z.enum([
  "response_lost",
  "timeout",
  "host_unreachable",
]);
export const UnknownSchema: Schema<Unknown> = z.strictObject({
  outcome: z.literal("unknown"),
  call: CallIdSchema,
  cause: UnknownCauseSchema,
  resolve: z.strictObject({ how: z.literal("repeat_same_call") }),
});
