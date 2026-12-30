// A refusal on a line says what to write in the folder's words, never the core's name for it.
import type { AnchorId, OpId } from "@agentic-office/types";
import { expect, test } from "vitest";
import { folderReason } from "./refusal.ts";

test("two writes of one place in one batch are the save's fault and not the line's, and a reason with no words of its own names no code", () => {
  const twice = folderReason({ code: "batch_overlap", first: 0, second: 1, anchor: "k3v9qd" as AnchorId });
  expect(twice).toMatch(/the save's fault and not the line's.*this one in a save of its own/su);
  const other = folderReason({ code: "revert_blocked", op: 1 as OpId, dependents: [2 as OpId] });
  expect(other).toMatch(/put it back as the file has it/u);
  expect(`${twice} ${other}`).not.toMatch(/batch|overlap|revert|blocked|_/u);
});
