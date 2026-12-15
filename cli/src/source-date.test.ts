// A save dates what it writes by SOURCE_DATE_EPOCH, whole seconds since 1970 as reproducible builds set it, when the
// environment holds one: every tracked change and every comment. Without it, or with a value that is no whole number
// of seconds, the date is the clock's.
import { afterEach, describe, expect, it, vi } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(() => {
  vi.unstubAllEnvs();
  removeCopies();
});

const p = (t: string): string => `<w:p><w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;

/** The w:date of every revision and comment of a tracked save that changes words, adds a line and a comment. */
async function datesOfSave(): Promise<string[]> {
  const file = wordFile("Kiln log.docx", p("The kiln fires at dusk.") + p("Glaze the pots first."));
  expect((await runAo(["open", file, "--track"], {})).exit).toBe(0);
  editBody(file, (ls) =>
    ls.flatMap((l) =>
      l.endsWith("The kiln fires at dusk.")
        ? [
            l.replace("at dusk", "at noon"),
            '  ↳ comment on "noon": Cooler then.',
            "Stack the shelves loosely.",
          ]
        : [l],
    ),
  );
  const saved = await runAo(["save", file, "--track"], {});
  expect(saved.exit, saved.text).toBe(0);
  const marks = /<w:(?:ins|del|comment) [^>]*?w:date="([^"]+)"/gu;
  return [mainXml(file), mainXml(file, "/word/comments.xml")].flatMap((xml) =>
    [...xml.matchAll(marks)].map((m) => m[1] ?? ""),
  );
}

describe("the date a save writes", () => {
  // A turn's date moves to the next second its file has not used, so the save after an open is a second or so on.
  it("is SOURCE_DATE_EPOCH's when the environment sets it", async () => {
    vi.stubEnv("SOURCE_DATE_EPOCH", "1767225600");
    const dates = await datesOfSave();
    expect(dates.length).toBeGreaterThanOrEqual(4);
    expect(new Set(dates).size).toBe(1);
    expect(dates[0]).toMatch(/^2026-01-01T00:00:0\dZ$/u);
  });

  it.each(["", "1767225600.5", "soon"])(
    'is the clock\'s with SOURCE_DATE_EPOCH "%s"',
    async (v) => {
      vi.stubEnv("SOURCE_DATE_EPOCH", v);
      const from = Math.floor(Date.now() / 1000) * 1000;
      const dates = await datesOfSave();
      const to = Date.now() + 60_000;
      expect(dates.length).toBeGreaterThanOrEqual(4);
      for (const d of dates) expect(Date.parse(d) >= from && Date.parse(d) <= to, d).toBe(true);
    },
  );
});
