// A bullet's line is its paragraph alone: moved, deleted, typed anew or set at another depth, it leaves the deeper
// lines under it where they stand in the file. What the file's lines say, in their order and at their depths, is what
// the slide holds after the save. The random mixes are drawn from their number, so one that fails fails again.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

/** A bullet as "Kiln", or as "- Kiln" and "-- Kiln" one and two levels deeper. */
type Line = string;
const depth = (l: Line): number => /^-*/u.exec(l)?.[0].length ?? 0;
const words = (l: Line): string => l.replace(/^-+ /u, "");

/** A deck of one slide, a title over a content placeholder of `lines`. */
const deck = (lines: readonly Line[]): Uint8Array =>
  smallDeck("Kiln rota", [
    {
      layout: "Title and Content",
      pieces: [
        titleOf("Kiln rota"),
        {
          kind: "shape",
          name: "Content 2",
          ph: { type: "body", idx: 1 },
          body: { paras: lines.map((l) => ({ level: depth(l) + 1, runs: [{ text: words(l) }] })) },
        },
      ],
    },
  ]);

const BULLET = /^( +)(?:\{[a-z0-9]+\} )?(?:[•◦▪] )?(.+)$/u;

/** The slide's bullets as its XML holds them. */
function saved(file: string): Line[] {
  const body = /<p:ph[^>]*idx="1"\/>.*?<\/p:sp>/su.exec(deckPart(file, "/ppt/slides/slide1.xml"))?.[0] ?? "";
  return [...body.matchAll(/<a:p>(.*?)<\/a:p>/gsu)].map((m) => {
    const level = Number(/<a:pPr[^>]* lvl="(\d)"/u.exec(m[1] ?? "")?.[1] ?? 0);
    const text = [...(m[1] ?? "").matchAll(/<a:t>([^<]*)</gu)].map((t) => t[1]).join("");
    return level === 0 ? text : `${"-".repeat(level)} ${text}`;
  });
}

/** The deck of `lines` saved with its bullets' lines, whole as the file has them, made `to`; and the lines asked. */
async function linesMade(lines: readonly Line[], to: (own: string[]) => string[]) {
  const file = written("Kiln rota.pptx", deck(lines));
  expect((await ao("open", file)).exit).toBe(0);
  const path = slidePath(file, 1);
  const all = readFileSync(path, "utf8").split("\n");
  const own = all.filter((l) => BULLET.test(l) && !l.includes("⚑"));
  expect(own).toHaveLength(lines.length);
  const at = all.indexOf(own[0] ?? "");
  const made = to(own);
  writeFileSync(path, [...all.slice(0, at), ...made, ...all.slice(at).filter((l) => !own.includes(l))].join("\n"));
  const out = await ao("save", file);
  const asked = made.map((l) => {
    const m = BULLET.exec(l);
    const deep = ((m?.[1]?.length ?? 2) - 2) / 2;
    return deep === 0 ? (m?.[2] ?? "") : `${"-".repeat(deep)} ${m?.[2] ?? ""}`;
  });
  return { file, ...out, asked };
}

const SEASON = ["Before the season", "Moorings", "- North quay", "- South quay", "After the season"];

it("moves a bullet's line alone where the deeper lines under it stay", async () => {
  const { file, exit, asked } = await linesMade(["Kiln", "Raku", "- Slip", "- Trug"], ([a = "", b = "", ...rest]) => [b, a, ...rest]);
  expect(asked).toEqual(["Raku", "Kiln", "- Slip", "- Trug"]);
  expect({ exit, lines: saved(file) }).toEqual({ exit: 0, lines: asked });
});

it.each<[string, (own: string[]) => string[]]>([
  ["is deleted", (own) => own.filter((l) => !l.includes("Moorings"))],
  ["is typed anew without its anchor", (own) => own.map((l) => (l.includes("Moorings") ? "  • Berths" : l))],
  [
    "is deleted and they are set a level higher",
    (own) => own.flatMap((l) => (l.includes("Moorings") ? [] : [l.replace(/^ {4}/u, "  ")])),
  ],
  ["is deleted with one of them", (own) => own.filter((l) => !/Moorings|South/u.test(l))],
  ["is deleted with all of them", (own) => own.filter((l) => !/Moorings|quay/u.test(l))],
  ["goes last without them", (own) => [...own.filter((l) => !l.includes("Moorings")), own[1] ?? ""]],
  ["goes last with them", (own) => [own[0] ?? "", own[4] ?? "", own[1] ?? "", own[2] ?? "", own[3] ?? ""]],
])("keeps the deeper lines of the file where the bullet above them %s", async (_, to) => {
  const { file, exit, asked } = await linesMade(SEASON, to);
  expect({ exit, lines: saved(file) }).toEqual({ exit: 0, lines: asked });
});

it("keeps the deeper lines where no bullet stands above them any more", async () => {
  const { file, exit, asked } = await linesMade(["Moorings", "- North quay", "- South quay"], (own) => own.slice(1));
  expect({ exit, lines: saved(file) }).toEqual({ exit: 0, lines: asked });
});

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

const NAMES = ["Kiln", "Raku", "Slip", "Trug", "Quern", "Saggar", "Cone", "Bisque", "Glaze"];

const CASES = Array.from({ length: Number(process.env["LINE_CASES"] ?? 16) }, (_, k) => k + Number(process.env["LINE_FROM"] ?? 0));

it.each(CASES)("saves the bullets as the file's lines say, mix %i", async (seed) => {
  const pick = drawn(seed);
  let deep = 0;
  const lines = NAMES.slice(0, 4 + pick(6)).map((n, i) => {
    deep = i === 0 ? 0 : Math.min(deep + 1, pick(3));
    return deep === 0 ? n : `${"-".repeat(deep)} ${n}`;
  });
  const did: string[] = [];
  const { file, exit, text, asked } = await linesMade(lines, (own) => {
    const now = [...own];
    for (let k = 0; k <= pick(4); k++) {
      const [at, to] = [pick(now.length), pick(now.length + 1)];
      const kind = ["moved", "moved", "deleted", "new", "deeper", "higher", "reworded"][pick(7)] ?? "";
      did.push(`${kind} ${at} ${to}`);
      const line = now[at] ?? "";
      if (kind === "moved") now.splice(Math.min(to, now.length - 1), 0, ...now.splice(at, 1));
      else if (kind === "deleted" && now.length > 1) now.splice(at, 1);
      else if (kind === "new") now.splice(to, 0, `${"  ".repeat(1 + pick(3))}• New ${k}`);
      else if (kind === "deeper" && /^ {2,4}\S/u.test(line)) now[at] = `  ${line}`;
      else if (kind === "higher" && line.startsWith("    ")) now[at] = line.slice(2);
      else if (kind === "reworded") now[at] = `${line} pot`;
    }
    return now;
  });
  expect({ lines, did, exit, now: saved(file), said: /ot written/u.test(text) }).toEqual({ lines, did, exit: 0, now: asked, said: false });
});
