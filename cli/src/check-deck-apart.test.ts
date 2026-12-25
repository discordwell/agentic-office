// What ao check asks for where a slide is full: a figure under words is given the size and place in which the two
// stand clear, and words over the master's band the size, or the paragraphs to move, that keep them off it. Each, done
// as said, leaves nothing to say. A piece that stands twice in one place is said to.
import type { PartName } from "@agentic-office/types";
import { afterEach, expect, it } from "vitest";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { runAo } from "./cli.ts";
import { masterPictureOn } from "./testing/deck-ink.ts";
import { masterBandOn, partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";
import { bandPng } from "./testing/png.ts";

afterEach(removeCopies);

async function findings(deck: Uint8Array): Promise<string[]> {
  const { text } = await runAo(["check", written("Kiln.pptx", deck)], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const INK = { rgb: "14304A" };
const page = (pieces: readonly GPiece[]): Uint8Array => smallDeck("Kiln", [{ layout: "Title Only", pieces: [titleOf("What the kiln burns"), ...pieces] }]);
/** A text box from `y`, `h` high, with a paragraph a line. */
const text = (name: string, y: number, h: number, lines: readonly string[], size: number): GPiece => ({
  ...{ kind: "shape", name, textBox: true, box: box(1, y, 7, h) },
  body: { paras: lines.map((t) => ({ runs: [{ text: t, size, color: INK }] })), anchor: "t" },
});
const LOADS = ["Oak burns longest and is kept for the night", "Birch lights fast", "Pine is for the first hour alone", "Ash needs no drying"];

it("names the size and place of a figure that stands clear of the words over it, where neither has room to move", async () => {
  const on = (figure: readonly [number, number, number, number]): Uint8Array =>
    page([
      { kind: "shape", name: "Flame", geom: "rect", fill: { rgb: "C55A11" }, box: box(...figure) },
      text("Unit", 1.68, 0.4, ["By the load"], 14),
      text("Loads", 1.9, 1.35, LOADS, 18),
      boxOf("Caption", 5.55, "Heat by the hour", { size: 14, color: INK }),
    ]);
  const [said = "", ...rest] = await findings(on([1.5, 3, 5, 2.5]));
  expect(rest).toEqual([]);
  const place = / Make the rectangle ([\d.]+) in wide and ([\d.]+) in high, with its left edge at ([\d.]+) in and its top at ([\d.]+) in, so that the two stand clear\.$/u.exec(said);
  const [w = 0, h = 0, x = 0, y = 0] = (place ?? []).slice(1).map(Number);
  expect({ said, foot: Math.abs(y + h - 5.5) < 0.02, shape: Math.abs(w / h - 2) < 0.02 }).toEqual({ said: expect.stringContaining("Make the rectangle"), foot: true, shape: true });
  expect(await findings(on([x, y, w, h]))).toEqual([]);
});

it("does not send words up onto the heading that they touch by a hair already", async () => {
  const on = (top: number): Uint8Array =>
    page([{ kind: "shape", name: "Flame", geom: "rect", fill: { rgb: "C55A11" }, box: box(1.5, top, 5, 2.5) }, text("Unit", 1.73, 0.4, ["By the load"], 14), text("Loads", 1.9, 1.35, LOADS, 18)]);
  const [said = "", ...rest] = await findings(on(3));
  expect(rest).toEqual([]);
  const to = Number(/it runs over the rectangle, .*\. Move the rectangle down [\d.]+ in: its top at ([\d.]+) in, not 3\.00 in\.$/u.exec(said)?.[1]);
  expect(to, said).toBeGreaterThan(3.1);
  expect(await findings(on(to))).toEqual([]);
});

it("names the size that keeps words off a band of the master, and the paragraphs that would, where they have no room above", async () => {
  const on = (size: number, lines = LOADS): Uint8Array => masterBandOn(page([boxOf("Note", 4.6, "By the load", { size: 14, color: INK }), text("Loads", 5.2, 2, lines, size)]));
  const [said = "", ...rest] = await findings(on(24));
  expect(rest).toEqual([]);
  const [, paras = "0", pt = "24"] = /its words run over the master's shape, .*\. Move its last (?:(\d+) )?paragraphs? to another slide, or set its text at (\d+) pt, not 24 pt, to keep its words off the master's shape\.$/u.exec(said) ?? [];
  expect({ said, pt: Number(pt) < 24 }).toEqual({ said: expect.stringContaining("to another slide, or set its text at"), pt: true });
  expect(await findings(on(Number(pt)))).toEqual([]);
  expect(await findings(on(24, LOADS.slice(0, -Number(paras))))).toEqual([]);
});

it("reckons that size without the line spacing that the shrinking takes off, where the shrinking is to go", async () => {
  const spaced = '<a:lnSpc><a:spcPct val="150000"/></a:lnSpc>';
  const on = (size: number, fit: string): Uint8Array =>
    partsRewritten(
      masterBandOn(page([boxOf("Note", 4.6, "By the load", { size: 14, color: INK }), text("Loads", 5.2, 2, LOADS, size)])),
      () => ["/ppt/slides/slide1.xml" as PartName],
      (xml) => xml.replace(/(name="Loads"[\s\S]*?<a:bodyPr\b[^>]*?)(?:\/>|>[\s\S]*?<\/a:bodyPr>)/u, `$1>${fit}</a:bodyPr>`).replace(/(name="Loads"[\s\S]*)/u, (own) => own.replace(/<a:pPr\b[^>]*?(?:\/>|>)|<a:p>(?!<a:pPr)/gu, (m) => (m === "<a:p>" ? `<a:p><a:pPr>${spaced}</a:pPr>` : m))),
    );
  const [said = "", ...rest] = await findings(on(24, '<a:normAutofit fontScale="90000" lnSpcReduction="20000"/>'));
  expect(rest).toEqual([]);
  const [, pt = "24"] = /set its text at (\d+) pt, not 24 pt, with its shrinking on overflow taken off, to keep its words off the master's shape\.$/u.exec(said) ?? [];
  expect({ said, pt: Number(pt) < 24 }).toEqual({ said: expect.stringContaining("with its shrinking on overflow taken off"), pt: true });
  expect(await findings(on(Number(pt), "<a:noAutofit/>"))).toEqual([]);
});

it("sends no words of a poster, one slide as wide as a wall, to another slide", async () => {
  const poster = partsRewritten(
    masterBandOn(page([boxOf("Note", 4.6, "By the load", { size: 14, color: INK }), text("Loads", 5.2, 2, LOADS, 24)])),
    () => ["/ppt/presentation.xml" as PartName],
    (xml) => xml.replace(/<p:sldSz [^>]*>/u, '<p:sldSz cx="21945600" cy="6858000"/>'),
  );
  const said = (await findings(poster)).join("\n");
  expect(said).toContain("Make room for them by moving what stands beside or under them, or set its text at");
  expect(said).not.toContain("another slide");
});

it("says that a piece stands twice in one place", async () => {
  const card = (name: string): GPiece => ({ ...{ kind: "shape", name, geom: "rect", fill: INK, box: box(1, 3, 4, 1.5) }, body: { paras: [{ runs: [{ text: "Damper shut", size: 18, color: { rgb: "FFFFFF" } }] }] } });
  expect(await findings(page([card("Damper"), card("Damper again")]))).toEqual([expect.stringMatching(/It stands there twice: take one of the two out, or give it a place of its own\.$/u)]);
});

it("does not call a band as wide as the slide, behind the place of its titles, a picture that the words run into", async () => {
  const on = (x: number, w: number): Promise<string[]> => findings(masterPictureOn(page([]), bandPng(400, 40, 0, 390), { x, y: 0.6, w, h: 0.8 }));
  expect(await on(0, 13.33)).toEqual([]);
  expect(await on(0, 3)).toEqual([expect.stringMatching(/^- the slide master, picture "Band picture": .* run into it\. Move it on the slide master to the \w+ \w+, with its left edge at [\d.]+ in and its top at [\d.]+ in, 3\.00 in wide and 0\.80 in high, where it is clear /u)]);
});
