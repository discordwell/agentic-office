// The read behind a join onto a cut, as a program makes it at each pause in somebody's typing: it begins with what the
// join made of the file, as the one behind a change does. Its work is counted in calls of functions, not in time.
import { Session } from "node:inspector/promises";
import { expect, test } from "vitest";
import { forget } from "../index.ts";
import { changed, reading } from "../testing/calls.ts";
import { cutOf, joined } from "../testing/cuts.ts";
import { para, run, word } from "../testing/word.ts";
import type { WordReading } from "../types.ts";

/** How many functions `work` calls, and what it gives. */
async function counted<T>(work: () => Promise<T>): Promise<{ readonly calls: number; readonly made: T }> {
  const session = new Session();
  session.connect();
  try {
    await session.post("Profiler.enable");
    await session.post("Profiler.startPreciseCoverage", { callCount: true, detailed: false });
    const made = await work();
    const { result } = await session.post("Profiler.takePreciseCoverage");
    const calls = result.flatMap((script) => script.functions).reduce((n, f) => n + (f.ranges[0]?.count ?? 0), 0);
    return { calls, made };
  } finally {
    session.disconnect();
  }
}

test("the read behind a join onto a cut works no more than one behind a change, each time, and says what one of a file never seen says", async () => {
  const clauses = Array.from({ length: 400 }, (_, k) => para(run(`Berth ${k} is let by the month.`)));
  let now = word(clauses.join(""));
  await reading(now);
  const held: { readonly file: Uint8Array; readonly said: WordReading }[] = [];
  for (const k of [40, 90]) {
    const base = await cutOf(now, `Berth ${k} `);
    const theirs = await changed(base.file, [{ find: "by the month", text: "by the week" }]);
    const { file } = await joined({ base, theirs: theirs.file, now });
    const behind = await counted(() => reading(file));
    now = (await changed(file, [{ find: `Berth ${k + 200} is let`, text: `Berth ${k + 200} is lent` }], { author: "Kim Ash" })).file;
    expect(behind.calls).toBeLessThan(1.1 * (await counted(() => reading(now))).calls);
    held.push({ file, said: behind.made });
  }
  for (const { file, said } of held) {
    forget();
    expect(await reading(file)).toEqual(said);
  }
});
