// A deck's anchor maps kept outside its folder lose their oldest past 200, but never one written in the last ten
// minutes: a burst of saves in other processes could otherwise drop the map a running save has just written, and
// leave its copied slide's second pass no anchors to write by.
import { existsSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { expect, it } from "vitest";
import type { VersionId } from "@agentic-office/types";
import { keepAnchors } from "@agentic-office/host/kept-anchors";

it("keeps every map written in the last ten minutes, however many are kept", () => {
  const versions: VersionId[] = Array.from(
    { length: 205 },
    (_, i) => `ver-kept-test-${process.pid}-${i}` as VersionId,
  );
  const path = (v: VersionId): string => join(tmpdir(), "ao-anchors", `${v}.json`);
  try {
    for (const v of versions) keepAnchors(v, { entries: [], retired: [] });
    expect(versions.filter((v) => !existsSync(path(v)))).toEqual([]);
  } finally {
    for (const v of versions) rmSync(path(v), { force: true });
  }
});
