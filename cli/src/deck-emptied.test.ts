// A slide this session's removals left mostly empty: ao look names it, how full its content area is now and was when
// the deck was opened, and asks for content from the request or the user, where the removals took its ink from a
// third of the area or more to under a third; not where words went and the area stays full. A stand-in soffice draws.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawing } from "./testing/toc.ts";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const OVENS = [
  "Ovens heat by six each weekday morning",
  "The rye starter is fed before the doors open",
  "Trays go back on the left rack once they cool",
  "Flour sacks stand on racks, never on the floor",
  "The night baker logs each oven's last firing",
  "Spare caps hang on the hooks by the sink",
  "Bread for the market van waits by the side door",
  "Leftover loaves are sliced for crumbs at closing",
];

/** A deck of a cover and two slides of OVENS, saved and closed, then opened again: the version a session opens. */
async function bakeryDeck(): Promise<string> {
  const file = written("Bakery.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  ["Oven rota", "Shop rules"].forEach((title, i) =>
    writeFileSync(
      join(`${file}.ao`, `slides/01${"ab"[i] ?? ""}.md`),
      [
        '# slide · layout "Title and Content"',
        `title: ${title}`,
        "content:",
        ...OVENS.map((t) => `  ${t}`),
        "",
      ].join("\n"),
    ),
  );
  expect((await ao("save", file)).exit).toBe(0);
  expect((await ao("close", file)).exit).toBe(0);
  expect((await ao("open", file)).exit).toBe(0);
  return file;
}

/** Slide n's file with each bullet line of OVENS that `keep` refuses removed. */
function cut(file: string, n: number, keep: (line: string) => boolean): void {
  const path = slidePath(file, n);
  const lines = readFileSync(path, "utf8").split("\n");
  writeFileSync(path, lines.filter((l) => !OVENS.some((t) => l.endsWith(t)) || keep(l)).join("\n"));
}

describe("a slide this session's removals left mostly empty", () => {
  it("is named by ao look, with how full it is now and was, and asked to be filled; a slide still full is not", async () => {
    const file = await bakeryDeck();
    // Slide 2 keeps one bullet of eight; slide 3 keeps every bullet, one cut to fewer words.
    cut(file, 2, (l) => l.endsWith(OVENS[0] ?? ""));
    const path = slidePath(file, 3);
    writeFileSync(
      path,
      readFileSync(path, "utf8").replace(
        "The rye starter is fed before the doors open",
        "The rye starter is fed",
      ),
    );
    expect((await ao("save", file)).exit).toBe(0);
    const look = await runAo(["look", file], drawing([["1"], ["2"], ["3"]]));
    const said = look.text.split("\n").filter((l) => l.includes("this session's removals"));
    expect(said).toHaveLength(1);
    const m = /^- slide 2: .* (\d+)% full \((\d+)% when the deck was opened\): (.*)$/u.exec(
      said[0] ?? "",
    );
    expect(Number(m?.[1] ?? 100)).toBeLessThan(100 / 3);
    expect(Number(m?.[2] ?? 0)).toBeGreaterThanOrEqual(100 / 3);
    expect(m?.[3]).toMatch(/fill it from the request, or ask the user/u);
  });
});
