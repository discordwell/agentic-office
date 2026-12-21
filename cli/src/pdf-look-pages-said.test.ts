// ao look's first line says what it drew: the pages asked for out of the file's count, not the whole count as if
// every page were drawn, and a page asked for that the file lacks is named.
import { existsSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pages } from "./testing/stamp-pages.ts";

afterEach(removeCopies);

const four = (): Uint8Array =>
  pages(
    [1, 2, 3, 4].map(
      (n) => `0 g BT /F1 11 Tf 72 700 Td (Lock ${n} is swept on the first Friday.) Tj ET`,
    ),
  );

it("names the pages it drew out of the file's count", async () => {
  const file = written("Lockgates.pdf", four());
  const all = await runAo(["look", file], {});
  expect(all.text.split("\n")[0]).toMatch(/^4 pages of Lockgates\.pdf:$/u);
  const some = await runAo(["look", file, "--pages", "1,3"], {});
  expect(some.exit, some.text).toBe(0);
  expect(some.text.split("\n")[0]).toMatch(/^Pages 1 and 3 of the 4 pages of Lockgates\.pdf:$/u);
  const one = await runAo(["look", file, "--pages", "2"], {});
  expect(one.text.split("\n")[0]).toMatch(/^Page 2 of the 4 pages of Lockgates\.pdf:$/u);
  expect(existsSync(join(`${file}.pages`, "page-02.png"))).toBe(true);
});

it("names a page asked for that the file lacks", async () => {
  const file = written("Lockgates.pdf", four());
  const r = await runAo(["look", file, "--pages", "2,9"], {});
  expect(r.text.split("\n")[0]).toMatch(/^Page 2 of the 4 pages of Lockgates\.pdf:$/u);
  expect(r.text).toContain("No page 9: Lockgates.pdf has 4 pages.");
  const none = await runAo(["look", file, "--pages", "9"], {});
  expect(none.text.split("\n")[0]).toBe("No page drawn of the 4 pages of Lockgates.pdf:");
  expect(none.text).toContain("No page 9: Lockgates.pdf has 4 pages.");
});
