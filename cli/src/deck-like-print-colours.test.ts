// A new deck in the look of one whose layouts draw a picture in print colours (CMYK) has it in the screen colours of its
// own profile, one PNG for all of them, so that every program shows the same; the old deck keeps its picture.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterAll, expect, test } from "vitest";
import { DEFAULT_LIMITS, openPackage, packageParts, partBytes } from "@agentic-office/service/core";
import { decodePng } from "@agentic-office/service/core/pdf/projection";
import { ao } from "./testing/deck-folder.ts";
import { drawnDeck } from "./testing/drawn-deck.ts";
import { removeCopies, written } from "./testing/files.ts";
import { savedDeck } from "./testing/foot.ts";
import { freeFile } from "./testing/like-deck.ts";

afterAll(removeCopies);

/** 80% cyan, 20% magenta, 50% yellow and 10% black under a made press's profile, which draws it 89BAA6. */
const PRESS = readFileSync(join(import.meta.dirname, "testing/profiled/cmyk-v4.jpg"));

/** The deck's pictures by the name of their part. */
function mediaIn(file: string): Map<string, Uint8Array> {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const { doc } = opened;
  return new Map(
    packageParts(doc)
      .filter((p) => p.name.includes("/media/"))
      .map((p) => {
        const b = partBytes(doc, p.name);
        if (b?.ok !== true) throw new Error(p.name);
        return [p.name, b.bytes];
      }),
  );
}
const drawn = (file: string): string[] =>
  savedDeck(file).deck.masters.flatMap((m) => m.layouts.flatMap((l) => l.shapes.filter((p) => p.kind === "picture").map((p) => p.picture?.media ?? "none")));

test("a layout's picture in print colours is in screen colours in the new deck", async () => {
  const hives = freeFile("Hives.pptx");
  await ao("new", hives, "--like", written("Loom.pptx", drawnDeck()));
  writeFileSync(join(`${hives}.ao`, "slides", "01.md"), '# slide · layout "Title and table"\ntitle: Honey by hive\n');
  expect(await ao("save", hives)).toMatchObject({ exit: 0 });
  writeFileSync(join(dirname(hives), "press.jpg"), PRESS);
  const md = join(`${hives}.ao`, "master.md");
  writeFileSync(md, readFileSync(md, "utf8").replace(/^(\{\w+\} picture "Mark" on the layouts .*)\n {2}alt: .*$/mu, "$1: press.jpg\n  alt: Swatch"));
  expect(await ao("save", hives)).toMatchObject({ exit: 0 });
  const before = readFileSync(hives);
  expect([...mediaIn(hives).values()].some((b) => Buffer.from(b).equals(PRESS))).toBe(true);

  const wax = freeFile("Wax.pptx");
  const made = await ao("new", wax, "--like", hives);
  expect(made.exit).toBe(0);
  expect(made.text).toContain("One of those pictures was in print colours (CMYK), which programs show differently: here it is in the screen colours of its own profile.");
  const media = mediaIn(wax);
  expect([...media.keys()].filter((n) => !n.endsWith(".png"))).toEqual([]);
  const own = new Set(drawn(wax));
  expect(own.size).toBe(1);
  expect(drawn(wax)).toHaveLength(drawn(hives).length);
  const { width, height, rgb } = decodePng(media.get([...own][0] ?? "") ?? new Uint8Array());
  const at = 3 * ((height >> 1) * width + (width >> 1));
  [0x89, 0xba, 0xa6].forEach((v, k) => expect(Math.abs((rgb[at + k] ?? 0) - v)).toBeLessThanOrEqual(3));
  expect(readFileSync(hives).equals(before)).toBe(true);
});
