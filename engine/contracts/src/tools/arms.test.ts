// An arm file's [domain.doc] table: each arm sets one key, a missing key takes the control's value, and
// an unknown key is refused. The tables are written here as smol-toml parses the arm files.
import { describe, expect, it } from "vitest";
import { z } from "zod";
import { CONTROL_SWITCHES, DocArmSwitchesSchema } from "../arms.ts";

const TABLES = [
  ["edit-by-text", { editTargets: "anchor_or_text" }],
  ["finish-with-writes", { finishWithWrites: true }],
  ["batch-prompt", { batchSentence: true }],
  ["tight-descriptions", { descriptions: "tight" }],
  ["bare-refusal", { refusals: "bare" }],
] as const;

describe("DocArmSwitchesSchema", () => {
  it.each(TABLES)("the [domain.doc] table of %s parses to its switches", (_, table) => {
    expect(z.parse(DocArmSwitchesSchema, table)).toEqual({ ...CONTROL_SWITCHES, ...table });
  });

  it("a [domain.doc] table with an unknown key is refused", () => {
    expect(z.safeParse(DocArmSwitchesSchema, { editTarget: "anchor_or_text" }).success).toBe(false);
  });

  it("a table that names no switch is the control", () => {
    expect(z.parse(DocArmSwitchesSchema, {})).toEqual(CONTROL_SWITCHES);
  });

  it("two text switches in one table are refused, and a bare refusal joins any one", () => {
    const two = { editTargets: "anchor_or_text", finishWithWrites: true };
    expect(z.safeParse(DocArmSwitchesSchema, two).success).toBe(false);
    const withBare = { editTargets: "anchor_or_text", refusals: "bare" };
    expect(z.safeParse(DocArmSwitchesSchema, withBare).success).toBe(true);
  });
});
