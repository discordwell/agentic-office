// A refusal on a line says what to write in the folder's words: two writes of one place in one batch, or a reason
// with no words of its own, never reach the agent as the core's name for them.
import type { AnchorId, OpId } from "@agentic-office/types";
import { describe, expect, it } from "vitest";
import { folderReason } from "./refusal.ts";

describe("a refusal's words on a line", () => {
  it("two writes of one place in one batch are the save's fault, and the line goes in a save of its own", () => {
    const said = folderReason({
      code: "batch_overlap",
      first: 0,
      second: 1,
      anchor: "k3v9qd" as AnchorId,
    });
    expect(said).not.toMatch(/batch|overlap/u);
    expect(said).toMatch(/the save's fault and not the line's/u);
    expect(said).toMatch(/this one in a save of its own/u);
  });

  it("a reason with no words of its own names no code", () => {
    const said = folderReason({
      code: "revert_blocked",
      op: 1 as OpId,
      dependents: [2 as OpId],
    });
    expect(said).not.toMatch(/revert|blocked|_/u);
    expect(said).toMatch(/put it back as the file has it/u);
  });
});
