// What a long Word file costs. One changed word is counted and not timed: how many functions run for each paragraph that
// the file has more, so that a pass over the whole file that somebody adds to a call shows here. Many changed lines are timed.
import { Session } from "node:inspector/promises";
import { afterAll, beforeAll, expect, test } from "vitest";
import { cut, forget, join, read } from "../index.ts";
import { BY, changed, reading } from "../testing/calls.ts";
import { HEADING, ITEM, para, run, table, word } from "../testing/word.ts";
import { saved } from "../testing/word-folder.ts";

const letter = (length: number): Uint8Array =>
  word(
    Array.from({ length }, (_, k) => {
      if (k % 40 === 0) return para(run(`Berths of quay ${k}`), { props: HEADING });
      if (k % 40 === 20) return table([["Boat", "Berth"], [`Boat ${k}`, `Berth ${k}`]]);
      return para(run(`Berth ${k} is let `) + run(`for ${k} days a year.`), k % 4 === 1 ? { props: ITEM } : {});
    }).join(""),
  );

const v8 = new Session();
beforeAll(async () => {
  v8.connect();
  await v8.post("Profiler.enable");
  await v8.post("Profiler.startPreciseCoverage", { callCount: true, detailed: false });
});
afterAll(async () => {
  await v8.post("Profiler.stopPreciseCoverage");
  v8.disconnect();
});

/** What `work` gives, and how many calls of our own functions it took. */
async function counted<T>(work: () => Promise<T>): Promise<readonly [T, number]> {
  await v8.post("Profiler.takePreciseCoverage");
  const out = await work();
  const { result } = await v8.post("Profiler.takePreciseCoverage");
  const own = result.filter((f) => /\/(?:engine|calls)\//u.test(f.url) && !f.url.includes("/node_modules/"));
  return [out, own.flatMap((f) => f.functions).reduce((n, f) => n + (f.ranges[0]?.count ?? 0), 0)];
}

/** The calls for one changed word in the result of an earlier change, for one tracked, for a join onto a cut, and for a read of what that gives. */
async function calls(paragraphs: number): Promise<{ plain: number; tracked: number; join: number; read: number }> {
  forget();
  const file = letter(paragraphs);
  const days = (k: number, now: number): { find: string; text: string }[] => [{ find: `for ${k} days`, text: `for ${now} days` }];
  const first = await changed(file, days(102, 11));
  const [once, plain] = await counted(() => changed(first.file, days(303, 12)));
  const [now, tracked] = await counted(() => changed(once.file, days(507, 13), { tracked: true }));
  const part = await cut(file, [(await reading(file)).lines.find((l) => l.text.startsWith("Berth 702 "))?.line ?? ""]);
  if (!part.ok) throw new Error(JSON.stringify(part.refused));
  const theirs = await changed(part.file, days(702, 14));
  const [joined, joining] = await counted(() => join({ base: { file: part.file, places: part.places }, theirs: theirs.file, now: now.file }, { ...BY, tracked: false }));
  if (!joined.ok) throw new Error(JSON.stringify(joined.refused));
  const [, reads] = await counted(() => read(joined.file));
  return { plain, tracked, join: joining, read: reads };
}

/** As many as today, and four more; a join lays out the lines that the read behind it tells. Set them down when they fall. What makes them rise looks at every paragraph for one word: let it look at the changed ones. */
const MOST = { plain: 354, tracked: 383, join: 228, read: 20 };

test("one changed word takes no more work for each paragraph that a file has more", async () => {
  // What is made once in a process is made.
  await calls(800);
  const [short, long] = [await calls(1000), await calls(2000)];
  for (const [what, most] of Object.entries(MOST) as [keyof typeof MOST, number][]) expect((long[what] - short[what]) / 1000, what).toBeLessThan(most);
});

test("four times the lines changed in one save take about four times as long, tracked or not", async () => {
  const file = word(Array.from({ length: 240 }, (_, k) => para(run(`Berth ${k} is let for ${k} days.`))).join(""));
  for (const tracked of [false, true]) {
    const seconds = async (n: number): Promise<number> => {
      const from = performance.now();
      const s = await saved(file, (all) => all.map((l, k) => (k < n ? l.replace(/is let for \d+/u, "is hired for 9") : l)), { tracked });
      expect([s.problems, s.xml().split("hired").length - 1]).toEqual([[], n]);
      return performance.now() - from;
    };
    await seconds(60);
    const [few, many] = [await seconds(60), await seconds(240)];
    expect(many).toBeLessThan(7 * few);
  }
});
