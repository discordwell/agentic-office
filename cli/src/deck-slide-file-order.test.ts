// After a save the slides stand in the order of the folder's file names, whatever the save does to them: slides copied,
// new, renamed and deleted, in any mix. Each case is drawn from its number, so a case that fails fails again.
import { readdirSync, readFileSync, renameSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { savedDeck } from "./testing/foot.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const TITLES = ["Kiln", "Raku", "Slip", "Trug", "Quern"];
const DECK = smallDeck(
  "Kiln rota",
  TITLES.map((t) => ({ layout: "Title Only", pieces: [titleOf(t)] })),
);

/** A number from 0 to below n, the next of its seed's. */
function drawn(seed: number): (n: number) => number {
  let x = (seed + 1) * 2654435761;
  return (n) => {
    x ^= x << 13;
    x ^= x >>> 17;
    x ^= x << 5;
    return (x >>> 0) % n;
  };
}

/** The titles the folder's files say, in the order of their names. */
const titlesIn = (dir: string): string[] =>
  readdirSync(dir)
    .sort()
    .map((f) => /^(?:\{[a-z0-9]+\} )?title\b.*?: (.+)$/mu.exec(readFileSync(join(dir, f), "utf8"))?.[1] ?? "?");

/** The saved slides' words, which are their titles', in the deck's order. */
function titlesOf(file: string): string[] {
  const { deck, xml } = savedDeck(file);
  return deck.slides.map((s) => [...xml(s.part).matchAll(/<a:t>([^<]*)</gu)].map((m) => m[1]).join(""));
}

/** One to five changes of the slide files, each with a name no file has, and what each was. */
function changeFiles(dir: string, seed: number): string[] {
  const pick = drawn(seed);
  const own = readdirSync(dir).sort();
  const name = (): string => {
    const at = `${String(pick(own.length + 2)).padStart(2, "0")}${"abcdefgh"[pick(8)] ?? ""}${"abcdefgh"[pick(8)] ?? ""}.md`;
    return readdirSync(dir).includes(at) ? name() : at;
  };
  return Array.from({ length: 1 + pick(5) }, (_, k) => {
    const [to, of] = [name(), own[pick(own.length)] ?? ""];
    const kind = ["copied", "copied", "new", "renamed", "deleted"][pick(5)] ?? "";
    if (kind === "new" || !readdirSync(dir).includes(of)) {
      writeFileSync(join(dir, to), `# slide · layout "Title Only"\ntitle: New ${k}\n`);
      return `${to} new`;
    }
    if (kind === "copied") {
      const text = readFileSync(join(dir, of), "utf8");
      writeFileSync(join(dir, to), pick(3) === 0 ? text : text.replace(/^(\{[a-z0-9]+\} title\b.*?: ).+$/mu, `$1Copy ${k}`));
    } else if (kind === "renamed") renameSync(join(dir, of), join(dir, to));
    else if (readdirSync(dir).length > 1) rmSync(join(dir, of));
    return `${of} ${kind} ${to}`;
  });
}

const CASES = Array.from({ length: Number(process.env["ORDER_CASES"] ?? 16) }, (_, k) => k + Number(process.env["ORDER_FROM"] ?? 0));

it.each(CASES)("leaves the slides in the order of their files' names, mix %i", async (seed) => {
  const file = written("Kiln rota.pptx", DECK);
  expect((await ao("open", file)).exit).toBe(0);
  const dir = join(`${file}.ao`, "slides");
  const did = changeFiles(dir, seed);
  const asked = titlesIn(dir);
  const saved = await ao("save", file);
  expect({ did, slides: titlesOf(file) }).toEqual({ did, slides: asked });
  expect(saved.text).not.toContain("ot written");
});
