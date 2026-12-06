import { describe, expect, test } from "vitest";
import { type PathConstraint, pathFacts } from "./index.ts";

const file: PathConstraint = { pointers: ["/file_path"], within: "/workspace" };

function inside(constraint: PathConstraint, input: unknown): boolean[] {
  return pathFacts(constraint, input).map((f) => f.inside);
}

describe("path facts for a tool's path constraint", () => {
  test("a path under /workspace is inside, and one elsewhere is not", () => {
    expect(inside(file, { file_path: "/workspace/src/a.ts" })).toEqual([true]);
    expect(inside(file, { file_path: "/workspace" })).toEqual([true]);
    expect(inside(file, { file_path: "/etc/passwd" })).toEqual([false]);
    expect(inside(file, { file_path: "/workspace-other/a" })).toEqual([false]);
  });

  test("dot segments resolve before the test, so .. cannot climb out", () => {
    expect(inside(file, { file_path: "/workspace/../etc/passwd" })).toEqual([false]);
    expect(inside(file, { file_path: "/workspace/a/../b" })).toEqual([true]);
    expect(pathFacts(file, { file_path: "/workspace/./a//b/../c" })[0]?.resolved).toBe(
      "/workspace/a/c",
    );
  });

  test("a relative path is read against the root", () => {
    expect(inside(file, { file_path: "src/a.ts" })).toEqual([true]);
    expect(inside(file, { file_path: "../../etc/passwd" })).toEqual([false]);
  });

  test("a star steps into every element of an array, and an array of paths gives one fact each", () => {
    const changes: PathConstraint = {
      pointers: ["/changes/*/path", "/also"],
      within: "/workspace",
    };
    const facts = pathFacts(changes, {
      changes: [{ path: "/workspace/a" }, { path: "/tmp/b" }],
      also: ["/workspace/c", "/root/d"],
    });
    expect(facts.map((f) => [f.pointer, f.inside])).toEqual([
      ["/changes/0/path", true],
      ["/changes/1/path", false],
      ["/also/0", true],
      ["/also/1", false],
    ]);
  });

  test("an absent optional path gives no fact", () => {
    expect(pathFacts({ pointers: ["/path"], within: "/workspace" }, { pattern: "*.ts" })).toEqual(
      [],
    );
  });
});
