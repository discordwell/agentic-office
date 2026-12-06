// This file augments neither registry, so removing one fails here.
import type { JsonSchema } from "@agentic-office/ids";
import { describe, expect, expectTypeOf, it } from "vitest";
import { z } from "zod";
import {
  toJsonSchema,
  type JobName,
  type JobPrograms,
  type RegisteredTool,
  type Risk,
  type Schema,
  type ToolName,
  type Tools,
} from "./index.ts";

describe("tool types", () => {
  it("a tool name is a domain, a dot, and a name", () => {
    expectTypeOf<"doc.edit">().toExtend<ToolName>();
    expectTypeOf<"edit">().not.toExtend<ToolName>();
  });

  it("with nothing registered, there is no registered tool and no job name", () => {
    expectTypeOf<keyof Tools>().toEqualTypeOf<never>();
    expectTypeOf<RegisteredTool>().toEqualTypeOf<never>();
    expectTypeOf<keyof JobPrograms>().toEqualTypeOf<never>();
    expectTypeOf<JobName>().toEqualTypeOf<never>();
  });

  it("there are four risk classes, and admin is not one", () => {
    expectTypeOf<Risk>().toEqualTypeOf<"read" | "write" | "external_effect" | "destructive">();
    expectTypeOf<"admin">().not.toExtend<Risk>();
  });

  it("a schema is a zod schema of its value's type", () => {
    expectTypeOf<z.ZodString>().toExtend<Schema<string>>();
    expectTypeOf<z.ZodNumber>().not.toExtend<Schema<string>>();
  });
});

describe("toJsonSchema", () => {
  const input = z.strictObject({
    path: z.string(),
    at: z.iso.datetime(),
    count: z.optional(z.int()),
  });

  it("writes a schema's input side as a JsonSchema with no dialect line, with no cast at the caller", () => {
    const json: JsonSchema = toJsonSchema(input);
    expect(json).toEqual({
      type: "object",
      properties: {
        path: { type: "string" },
        at: expect.objectContaining({ type: "string", format: "date-time" }),
        count: expect.objectContaining({ type: "integer" }),
      },
      required: ["path", "at"],
      additionalProperties: false,
    });
  });

  it("writes the output side when asked, so a defaulted field is required there", () => {
    const withDefault = z.object({ mode: z._default(z.enum(["a", "b"]), "a") });
    expect(toJsonSchema(withDefault).required).toBeUndefined();
    expect(toJsonSchema(withDefault, { io: "output" }).required).toEqual(["mode"]);
  });

  it("throws on what JSON Schema cannot express, unless told to write {} for it", () => {
    const big = z.object({ n: z.bigint() });
    expect(() => toJsonSchema(big)).toThrow(/cannot be represented/);
    expect(toJsonSchema(big, { unrepresentable: "any" })).toMatchObject({ properties: { n: {} } });
  });
});
