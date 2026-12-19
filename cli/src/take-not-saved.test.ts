// A save of turned ↳ lines alone (take.ts) that cannot write the file, as when the file changes on disk while ao
// writes it, says "Not saved" and leaves the folder as the agent left it: its turned lines stay, for the next save.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, expect, it, vi } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, removeCopies } from "./testing/files.ts";
import { pondRules, turn, wenna } from "./testing/pond.ts";

/** While set, the close of the second turn opened writes these bytes to the file: another writer, mid-write. */
const race: { file: string | null; bytes: Uint8Array | null; opened: number } = {
  file: null,
  bytes: null,
  opened: 0,
};

vi.mock("@agentic-office/host/session", async (real) => {
  const m = await real<typeof import("@agentic-office/host/session")>();
  return {
    ...m,
    openTurn: async (...args: Parameters<typeof m.openTurn>) => {
      const t = await m.openTurn(...args);
      if (race.file === null || ++race.opened !== 2) return t;
      const { file, bytes } = race;
      return {
        ...t,
        close: async (...also: Parameters<typeof t.close>) => {
          const s = await t.close(...also);
          if (file !== null && bytes !== null) writeFileSync(file, bytes);
          return s;
        },
      };
    },
  };
});

afterEach(() => {
  race.file = null;
  race.bytes = null;
  race.opened = 0;
  removeCopies();
});

const deletion = (l: string): boolean =>
  /↳ (pending|comment) deletion by Wenna Polglaze, [^:]*: "4,000"$/u.test(l);

it("a turned line's save that cannot write the file leaves the folder as the agent left it", async () => {
  const file = pondRules("Pond rules.docx");
  expect((await runAo(["bring", file, wenna()], {})).exit).toBe(0);
  turn(file, deletion, "pending", "comment");
  const turned = bodyLines(file);
  expect(turned.some((l) => l.includes("↳ comment deletion by Wenna Polglaze"))).toBe(true);
  // Another writer's version of the file lands while ao writes the turned line's.
  race.file = file;
  race.bytes = new Uint8Array(readFileSync(pondRules("Pond rules (other).docx")));
  const saved = await runAo(["save", file], {});
  expect(saved.exit).not.toBe(0);
  expect(saved.text).toMatch(/^Not saved: /u);
  expect(bodyLines(file)).toEqual(turned);
});
