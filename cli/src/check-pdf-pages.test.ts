// ao check on the pages of a PDF: one turned on its side or upside down, and one on other paper than the rest.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { turned, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

async function findings(now: Uint8Array, old: Uint8Array | null = null): Promise<string[]> {
  const against = old === null ? [] : ["--against", written("Season report, as it was.pdf", old)];
  const { text } = await runAo(["check", written("Season report.pdf", now), ...against], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const LEAF = (n: number): string[] => [
  words(72, 300, `Leaf ${n}. The moorings were let from the fourth of May.`),
  words(72, 320, `Boats came in ${n + 3} at a time, and left before the ebb.`),
];
/** A PDF of `n` pages on Letter paper, but for those `set` gives another paper or a turn. */
function pages(n: number, set: Readonly<Record<number, { readonly paper?: string; readonly turn?: number }>> = {}, leaf: (k: number) => string[] = LEAF): Uint8Array {
  const all = Array.from({ length: n }, (_, i) => i + 1);
  return pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    `<< /Type /Pages /Kids [${all.map((k) => `${2 * k + 2} 0 R`).join(" ")}] /Count ${n} >>`,
    "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    ...all.flatMap((k) => [
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${set[k]?.paper ?? "612 792"}] /Rotate ${set[k]?.turn ?? 0} /Contents ${2 * k + 3} 0 R /Resources << /Font << /F 3 0 R >> >> >>`,
      stream("", leaf(k).join("\n")),
    ]),
  ]);
}

describe("ao check on the pages of a PDF", () => {
  it("names a page whose words stand on their side or upside down since it was turned", async () => {
    expect(await findings(pages(3, { 2: { turn: 90 } }), pages(3))).toEqual(["- page 2: its words stand on their side. Set the page's turn (/Rotate) to 0, not 90."]);
    expect(await findings(pages(3, { 3: { turn: 180 } }))).toEqual(["- page 3: its words stand upside down. Set the page's turn (/Rotate) to 0, not 180."]);
    expect(await findings(pages(3, { 2: { turn: 90 } }), pages(3, { 2: { turn: 90 } }))).toEqual([]);
  });

  it("names new words drawn without the turn their page has", async () => {
    // Pages stored lying, whose words and turn make them read upright.
    const lying = (more: string): Uint8Array => pages(2, { 1: { paper: "792 612", turn: 90 }, 2: { paper: "792 612", turn: 90 } }, (k) => [...[0, 1].map((r) => turned(200 + 20 * r, 700, 90, `Leaf ${k}, row ${r + 1}. The moorings were let from May.`)), k === 1 ? more : ""]);
    expect(await findings(lying(words(300, 300, "Received 4 May 2027")), lying(""))).toEqual([
      `- page 1: "Received 4 May 2027" stands on its side, where the page's own words read upright. The page has a turn of its own (/Rotate 90): draw new words turned with it.`,
    ]);
    expect(await findings(lying(turned(400, 700, 90, "Received 4 May 2027")), lying(""))).toEqual([]);
  });

  it("leaves a wide table printed along the page's long side, and a page turned to be read", async () => {
    const table = (k: number): string[] => (k === 2 ? [0, 1, 2].map((r) => turned(200 + 20 * r, 700, 90, `Berth ${r + 1}, forty feet, let to the ferry by the season`)) : LEAF(k));
    expect(await findings(pages(3, {}, table))).toEqual([]);
    expect(await findings(pages(3, { 2: { turn: 90 } }, table), pages(3, {}, table))).toEqual([]);
  });

  it("leaves a wide page stood up among upright ones to be bound with them, and names one of a file of wide pages", async () => {
    const wide = { paper: "792 612" };
    const [was, now] = [pages(3, { 2: wide }), pages(3, { 2: { ...wide, turn: 270 } })];
    expect(await findings(now, was)).toEqual([]);
    expect(await findings(pages(3, { 1: wide, 2: { ...wide, turn: 270 }, 3: wide }), pages(3, { 1: wide, 2: wide, 3: wide }))).toEqual(["- page 2: its words stand on their side. Set the page's turn (/Rotate) to 0, not 270."]);
    expect(await findings(pages(3, { 2: { ...wide, turn: 180 } }), was)).toEqual([expect.stringContaining("page 2: its words stand upside down")]);
  });

  it("names pages on other paper than the rest, and none that were so before or are laid the other way", async () => {
    const said = "- page 4: it is A4 portrait, where the other pages are Letter portrait. Unless it was to keep its own, set it on the paper of the others, with the words still inside the margins.";
    expect(await findings(pages(4, { 4: { paper: "595 842" } }), pages(3))).toEqual([said]);
    expect(await findings(pages(4, { 4: { paper: "595 842" } }))).toEqual([said]);
    expect(await findings(pages(4, { 4: { paper: "595 842" } }), pages(4, { 4: { paper: "595 842" } }))).toEqual([]);
    expect(await findings(pages(4, { 4: { paper: "792 612" } }), pages(3))).toEqual([]);
    expect(await findings(pages(4, { 4: { paper: "612 1008" } }))).toEqual([]);
    expect(await findings(pages(3, { 1: { paper: "595 842" }, 2: { paper: "595 842" }, 3: { paper: "595 842" } }), pages(3))).toEqual([]);
    expect(await findings(pages(4, { 4: { paper: "3024 4032" } }), pages(3))).toEqual([
      "- page 4: it is 42 × 56 in, where the other pages are Letter portrait. Unless it was to keep its own, set it on the paper of the others, with the words still inside the margins.",
    ]);
  });

  it("leaves a page of Legal paper put behind Letter ones and a page cropped on its own paper, and names one set on another", async () => {
    const legal = { paper: "612 1008" };
    expect(await findings(pages(4, { 4: legal }), pages(3))).toEqual([]);
    expect(await findings(pages(3, { 2: legal }), pages(3))).toEqual([expect.stringMatching(/^- page 2: it is Legal portrait, where the other pages are Letter portrait\./u)]);
    expect(await findings(pages(3, { 2: { paper: "612 792] /CropBox [0 150 612 792" } }), pages(3))).toEqual([]);
    expect(await findings(pages(3, { 2: { paper: "612 642" } }), pages(3))).toEqual([expect.stringMatching(/^- page 2: it is 8\.5 × 8\.9 in,/u)]);
  });

  it("says nothing of the paper of a document put in whole, and names one or two pages put in on another", async () => {
    const [a4, legal] = [{ paper: "595 842" }, { paper: "612 1008" }];
    expect(await findings(pages(8, { 6: a4, 7: a4, 8: a4 }), pages(5))).toEqual([]);
    expect(await findings(pages(8, { 6: a4, 7: legal, 8: a4 }), pages(5))).toEqual([]);
    expect(await findings(pages(9, { 6: a4, 7: a4, 8: a4 }))).toEqual([]);
    expect(await findings(pages(8, { 3: a4, 7: a4, 8: a4 }), pages(5))).toEqual([expect.stringContaining("pages 3, 7 and 8: they are A4 portrait")]);
  });
});
