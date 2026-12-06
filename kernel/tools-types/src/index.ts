// Nothing here imports an implementation package, so a types-only package may import it.
//
// A registry is extended by augmenting this module, "@agentic-office/tools-types", which declares it, and never
// "@agentic-office/tools", which only re-exports it.
import type { JsonSchema } from "@agentic-office/ids";
import { z } from "zod";

/**
 * The open registry of tools. A package adds its tools by augmenting this module: `declare
 * module "@agentic-office/tools-types" { interface Tools { "doc.edit": typeof docEdit } }`.
 */
export interface Tools {}
export type RegisteredTool = Extract<keyof Tools, string>;

/**
 * The open registry of job programs: work that runs as a `job` Run, keyed by name, with the input it takes and the
 * output it returns. A package adds one the same way:
 * `declare module "@agentic-office/tools-types" { interface JobPrograms { ... } }`.
 */
export interface JobPrograms {}
export type JobName = Extract<keyof JobPrograms, string>;

/** "doc.edit" */
export type ToolName = `${string}.${string}`;

/** A procedure's or tool's risk class: ToolManifest.risk. */
export type Risk = "read" | "write" | "external_effect" | "destructive";

// zod's core type, not z.ZodType: the compiler still checks each schema against its interface, at a third of the
// processor time. Compose with z.nullable(s), not s.nullable().
export type Schema<T> = z.core.$ZodType<T>;

/**
 * The JSON Schema of a schema, as MCP and the model APIs read it: its input side unless io says "output". A schema that
 * JSON Schema cannot express throws, unless unrepresentable is "any", which writes {} for that part. z.toJSONSchema
 * builds plain JSON and its type says only unknown members, so this is the one place its output becomes a JsonSchema.
 */
export function toJsonSchema(
  schema: Schema<unknown>,
  options: { readonly io?: "input" | "output"; readonly unrepresentable?: "throw" | "any" } = {},
): JsonSchema {
  const { io = "input", unrepresentable = "throw" } = options;
  const { $schema: _dialect, ...json } = z.toJSONSchema(schema, { io, unrepresentable });
  return json as JsonSchema;
}
