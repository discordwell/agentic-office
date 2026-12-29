// What a save says of its own work beside the lines it wrote: what now stands on every slide, what another slide size
// leaves, the slides it left half empty with the lines that fill them, and chart values drawn otherwise than typed.
import { expect, test } from "vitest";
import { pngOf } from "@agentic-office/bench/generator/pptx";
import { harbour } from "@agentic-office/calls/testing/deck";
import { deckFolder } from "@agentic-office/calls/testing/deck-folder";
import { bandLines } from "@agentic-office/deck/bands";
import { footToldLines } from "@agentic-office/deck/foot-told";
import { sizedLines } from "@agentic-office/deck/sized";
import { pptxStarter } from "@agentic-office/service/core";
import { alikeLines } from "./alike.ts";
import { mastersTold } from "./master-told.ts";
import { chartReadback } from "./readback.ts";

const FOLDER = await deckFolder(harbour(), { pictures: { "logo.png": pngOf({ w: 40, h: 20, bands: ["C55A11"] }) } });
const START = await deckFolder(pptxStarter());
type Lines = (lines: string[]) => readonly string[];
const at = (words: string, to: (line: string) => string | readonly string[]): Lines => (ls) => ls.flatMap((l) => (l.includes(words) ? to(l) : [l]));

test("a footer, slide numbers and a logo are told with the slides that show them, and what lies over the logo", async () => {
  const foot = await FOLDER.saved({ "deck.md": (ls) => ls.map((l) => (l === "footer: " ? "footer: Harbour plan 2027" : l === "slide numbers: off" ? "slide numbers: on" : l)) });
  expect(footToldLines(FOLDER.layout.base, foot.layout.base, foot.layout.foot, foot.written)).toEqual([expect.stringMatching(/footer and the slide number are on slides 1-3,.*a slide added later gets both/u)]);
  const logo = await FOLDER.saved({ "master.md": (ls) => [...ls, "picture · x 7.00 y 2.20 w 1.00 h 0.50: logo.png", "  alt: The harbour's sign"] });
  expect(mastersTold(FOLDER.layout.base, logo.layout, logo.written)).toEqual([expect.stringMatching(/all 3 slides draw it.*On slide 3 the slide's own picture lies over it/u)]);
});

test("another slide size names each piece that it leaves past an edge or drawn smaller, with its line", async () => {
  const s = await FOLDER.saved({ "deck.md": (ls) => ls.map((l) => (l.startsWith("slide size:") ? "slide size: 7.50 × 7.50 in" : l)) });
  const [, ...lines] = sizedLines(FOLDER.layout.base, s.layout, s.written);
  expect(lines.map((l) => l.replace(/^- slides\/(\d+)-\w+\.md line (\d+) \{\w+\} /u, "$1 line $2, "))).toEqual([
    ...["01 line 2, title", "01 line 3, content", "02 line 2, title", "03 line 2, title"].map((l) => expect.stringContaining(`${l}: drawn smaller`) as string),
    '03 line 12, picture "Quay": 1.00 in past the right edge',
    "03 line 15, text box: 0.50 in past the right edge",
  ]);
  const words = await FOLDER.saved({ 1: at("Fees rise", (l) => l.replace("3%", "4%")) });
  expect(sizedLines(FOLDER.layout.base, words.layout, words.written)).toEqual([]);
});

test("a slide that a save leaves half empty is told with the form that its words ask for, and those lines fill it", async () => {
  const slide = (words: string, lines: readonly string[]): string => `# slide · layout "Title and Content"\ntitle: ${words}\ncontent:\n${lines.map((l) => `  ${l}`).join("\n")}\n`;
  const typed = {
    "slides/11.md": slide("The quay opens in three steps", ["- 4 May 2027: the crane comes", "- 11 May 2027: the rails go in", "- 1 June 2027: boats berth"]),
    "slides/12.md": slide("What the crew asks", ["- Longer hours: the gate shuts too early", "- A second crane: one is not enough", "- Dry sheds: the ropes rot"]),
    "slides/13.md": slide("Boats by month", ["| Month | Boats |", "| April | 120 |", "| May | 180 |", "| June | 240 |"]),
    "slides/14.md": slide("The yard in figures", ["| What | Figure |", "| Berths | 40 |", "| Depth | 3.5 m |", "| Fee | £12 |"]),
  };
  const s = await START.saved(typed);
  const empty = (of: typeof s): string[] => bandLines(START.layout.base, of.layout, new Set(of.layout.base.slides.slice(1).map((x) => x.anchor)), () => undefined).said.map((x) => x.line);
  const said = empty(s);
  const forms = said.map((l) => /lines (\d+) to (\d+):\n(.*)$/su.exec(l)?.slice(1) ?? []);
  expect(forms.map(([, , lines]) => lines?.split("\n")[0]?.trim())).toEqual(["pieces · timeline", "pieces · row", "chart column", "pieces · row"]);
  const filled = await s.saved(Object.fromEntries(forms.map(([from, to, lines = ""], k) => [k + 2, (ls: string[]) => ls.toSpliced(Number(from) - 1, Number(to) - Number(from) + 1, ...lines.split("\n").map((l) => l.slice(4)))])));
  expect([filled.not, empty(filled)]).toEqual([[], []]);
});

test("two slides in a row that show a list each are named with the lines that show one of them otherwise", async () => {
  const list = (words: string, ...lines: readonly string[]): string => `# slide · layout "Title and Content"\ntitle: ${words}\ncontent:\n${lines.map((l) => `  - ${l}`).join("\n")}\n`;
  const [asks, quay] = [list("What the crew asks", "Longer hours: the gate shuts too early", "A second crane: one is not enough", "Dry sheds: the ropes rot"), list("What the quay gets", "Lights: along the wall", "Rails: up to the shed", "Ropes: new ones in May")];
  const both = await START.saved({ "slides/11.md": asks, "slides/12.md": quay });
  expect(alikeLines(START.layout.base, both.layout, new Set())).toEqual([expect.stringMatching(/slides\/02-\w+\.md and slides\/03-\w+\.md each show a list.*pieces · row/su)]);
  const apart = await START.saved({ "slides/11.md": asks, "slides/12.md": '# slide · layout "Title Only"\ntitle: A pause\n', "slides/13.md": quay });
  expect(alikeLines(START.layout.base, apart.layout, new Set())).toEqual([]);
});

test("a chart's value that its number format draws otherwise than it was typed is named with that line", async () => {
  const whole = await FOLDER.saved({ 3: at("} chart", (l) => [l, "  number format: 0"]) });
  const said = async (values: string): Promise<string[]> => {
    const s = await whole.saved({ 3: at('"Boats"', (l) => l.replace("12 · 30", values)) });
    return chartReadback(s.written, s.layout, s.mine, whole.layout.base);
  };
  expect(await said("12.4 · 30.6")).toEqual([expect.stringMatching(/written as 12\.4 · 30\.6 · 44, drawn as 12 · 31 · 44 .*`number format:`/u)]);
  expect(await said("14 · 31")).toEqual([]);
});
