// Schemas for the shared ids and the tool contract's own values. JSON Schema output is tools-types' toJsonSchema.
// Each schema is annotated with its hand-written type, so the compiler checks one against the other.
import { z } from "zod";
import {
  idSchema,
  type ToolActor,
  type CallId,
  type SessionId,
  type Sha256,
  type TurnId,
} from "@agentic-office/ids";
import type { CorrectedCall, Schema, Surface, ToolName, ToolResult } from "./manifest.ts";

/** A brand has no runtime form: the schema checks the string's shape, and the parsed value carries the brand. */
export function brandedString<T extends string>(pattern?: RegExp): Schema<T> {
  const base = pattern === undefined ? z.string() : z.string().regex(pattern);
  return base.transform((s) => s as T);
}

export function brandedInt<T extends number>(min: number): Schema<T> {
  return z
    .number()
    .int()
    .min(min)
    .transform((n) => n as T);
}

export const SessionIdSchema: Schema<SessionId> = idSchema<"session">();
export const TurnIdSchema: Schema<TurnId> = brandedString<TurnId>();
export const CallIdSchema: Schema<CallId> = brandedString<CallId>();
export const Sha256Schema: Schema<Sha256> = brandedString<Sha256>(/^[0-9a-f]{64}$/);

export const ToolActorSchema: Schema<ToolActor> = z.strictObject({
  principal: z.string(),
  kind: z.enum(["agent", "person"]),
  author: z.string(),
});

export const ToolNameSchema: Schema<ToolName> = z.templateLiteral([z.string(), ".", z.string()]);
export const SurfaceSchema: Schema<Surface> = z.enum(["mcp", "cli"]);

export const CorrectedCallSchema: Schema<CorrectedCall> = z.strictObject({
  tool: ToolNameSchema,
  input: z.record(z.string(), z.unknown()),
});

export const ToolResultSchema: Schema<ToolResult<unknown>> = z.strictObject({
  output: z.unknown(),
  text: z.string(),
  exit: z.union([z.literal(0), z.literal(3), z.literal(4)]),
  images: z.exactOptional(
    z.array(z.strictObject({ mime: z.literal("image/png"), data: z.base64() })),
  ),
  untrusted: z.exactOptional(z.literal(true)),
});
