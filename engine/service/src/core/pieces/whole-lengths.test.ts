// A slide's lengths go from the fit to a flag, and from there into ao's state, whose schema reads whole EMU alone.
// TypeScript lets any number be asserted an Emu, so in the files that compute them a length is made one by wholeEmu.
import { readdirSync, readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { expect, it } from "vitest";

const sources = (folder: string): string[] => {
  const dir = fileURLToPath(new URL(folder, import.meta.url));
  return readdirSync(dir)
    .filter((n) => n.endsWith(".ts") && !n.endsWith(".test.ts"))
    .map((n) => `${dir}/${n}`);
};

it("no computed length of the fit or of a flag is asserted whole", () => {
  const files = [...sources("../fit"), ...sources("."), ...sources("../../session/deck")];
  expect(files.length).toBeGreaterThan(30);
  const asserted = files.flatMap((f) =>
    readFileSync(f, "utf8")
      .split("\n")
      .flatMap((l) => (/(?<!\b\d+)\sas Emu\b/u.test(l) ? [`${f}: ${l.trim()}: write wholeEmu(...)`] : [])),
  );
  expect(asserted).toEqual([]);
});
