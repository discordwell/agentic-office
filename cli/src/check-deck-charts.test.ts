// ao check on the charts of a deck that something else than ao wrote: one with no value stored, one whose figures are not
// those of its own data sheet, one whose legend lies over the plot, values printed over each other on the bars, an axis title
// too large, and names printed on bars below zero; and silence of what no reader sees, and of what stood so in the deck as it was.
import { copyFileSync, readFileSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { withChartSheet, withChartXml, withPart } from "./testing/chart-xml.ts";
import { ao, pieceAdded } from "./testing/deck-folder.ts";
import { footerDeck } from "./testing/decks.ts";
import { copied, removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A deck whose one chart, "Nets mended", draws a harbour's quays over two seasons. */
async function nets(kind = "column", quays = ["Slip", "Mole", "Dock"], rows: Readonly<Record<string, readonly number[]>> = { Spring: quays.map((_, i) => 41 + 3 * i), Autumn: quays.map((_, i) => 40 + 3 * i) }, size = "w 7.00 h 4.60"): Promise<string> {
  const file = written("Nets.pptx", footerDeck());
  await ao("open", file);
  const series = Object.entries(rows).map(([name, values]) => `  series "${name}": ${values.join(" · ")}\n`);
  pieceAdded(file, 1, `chart ${kind} · x 1.00 y 1.60 ${size}\n  title: Nets mended\n  categories: ${quays.join(" · ")}\n${series.join("")}`);
  const saved = await ao("save", file);
  expect(saved.exit, saved.text).toBe(0);
  return file;
}
/** A copy of the deck with its chart's part through `edit`, as a script writes it. */
function scripted(file: string, edit: (xml: string) => string): string {
  const to = copied(file, "Nets.pptx");
  writeFileSync(to, withChartXml(new Uint8Array(readFileSync(to)), edit));
  return to;
}
/** The lines on charts, of a check against the deck as it was, or alone: of a file no ao opened. */
async function said(now: string, old: string | null = null): Promise<string[]> {
  const { text } = await ao("check", now, ...(old === null ? [] : ["--against", old]));
  return text.split("\n").filter((l) => /^- .*the chart/u.test(l));
}

/** Every series' labels anew: its values at `pt`, or `shows`, and at the places `at` names, series by series. */
function relabelled(xml: string, pt: number, at: readonly string[] = [], shows = "Val"): string {
  const size = `<c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="${pt * 100}"/></a:pPr><a:endParaRPr lang="en-GB"/></a:p></c:txPr>`;
  const says = ["LegendKey", "Val", "CatName", "SerName", "Percent", "BubbleSize"].map((n) => `<c:show${n} val="${n === shows ? 1 : 0}"/>`).join("");
  let k = 0;
  return xml.replace(/<c:dLbls>.*?<\/c:dLbls>/gsu, "").replace(/<c:cat>/gu, () => {
    const pos = at[k++];
    return `<c:dLbls>${size}${pos === undefined ? "" : `<c:dLblPos val="${pos}"/>`}${says}</c:dLbls><c:cat>`;
  });
}

const CHART = '- slide 1, the chart "Nets mended": ';
const BOTH = "Write the same figures in the chart and in its data sheet (python-pptx: `chart.replace_data`).";
const NONE = /<c:val>(<c:numRef><c:f>[^<]*<\/c:f>)<c:numCache>.*?<\/c:numCache>/gsu;

describe("ao check of a deck's chart", () => {
  it("names one whose labels and axis follow its figures' format, which a script wrote anew without it", async () => {
    const shares = await nets("column", undefined, { Spring: [0.25, 0.4, 0.35] });
    /** Its figures in `code`, its labels theirs or in `own`. */
    const formed = (code: string, own: string | null = null, factor = 1): string =>
      scripted(shares, (x) => {
        const fixed = own === null ? "" : `<c:numFmt formatCode="${own}" sourceLinked="0"/>`;
        const linked = relabelled(x, 12).replace(/<c:numFmt [^>]*\/>/gu, "").replace(/<c:delete val="1"\/>/gu, '<c:delete val="0"/>').replace("<c:dLbls>", `<c:dLbls>${fixed}`);
        const figures = linked.replace(/<c:formatCode>[^<]*<\/c:formatCode>/gu, `<c:formatCode>${code}</c:formatCode>`);
        return factor === 1 ? figures : figures.replace(/<c:v>0\.(\d+)<\/c:v>/gu, (_, d: string) => `<c:v>${Number(`0.${d}`) * factor}</c:v>`);
      });
    const lines = async (now: string, old: string): Promise<string[]> => (await said(now, old)).filter((l) => l.includes("plain numbers"));
    expect(await lines(formed("General"), formed("0%"))).toEqual([
      '- slide 1 "Findings", the chart: its value labels and value axis show plain numbers now, "0.4" where the format it had shows "40%", as its figures were written without a number format. Give them the format `0%` again (python-pptx: `CategoryChartData(number_format=\'0%\')` for `chart.replace_data`).',
    ]);
    // Labels with a format of their own keep it, and the axis alone has lost its.
    expect(await lines(formed("General", "0%"), formed("0%", "0%"))).toEqual([expect.stringContaining('its value axis shows plain numbers now, "0.4"')]);
    // Another measure has no share to show; the same one of another year has.
    const series = (name: string): string => scripted(formed("General"), (x) => x.replace(/(<c:tx>.*?<c:v>)[^<]*/su, (_, before: string) => `${before}${name}`));
    expect(await lines(series("Nets mended"), formed("0%"))).toEqual([]);
    expect(await lines(series("Spring 2031"), formed("0%"))).toHaveLength(1);
    // The same format, another that was given, and a count of percent for a share.
    for (const [now, old] of [[formed("0%"), formed("0%")], [formed("0.0%"), formed("0%")], [formed("General", null, 100), formed("0%")], [formed("General"), formed("General")]] as const) expect(await lines(now, old)).toEqual([]);
  });

  it("names one that stores no value, which PowerPoint draws empty, once", async () => {
    const old = await nets();
    const empty = scripted(old, (x) => x.replace(NONE, "<c:val>$1"));
    expect(await said(empty, old)).toEqual([`${CHART}it draws nothing: no value is stored in it. ${BOTH}`]);
    expect(await said(empty)).toHaveLength(1);
    expect(await said(empty, copied(empty, "Was.pptx"))).toEqual([]);
  });

  it("says of one with no figure in its data sheet either to write them or to take it out, and nothing where words over it say why", async () => {
    const old = await nets();
    // Its values come from cells of its sheet that hold nothing.
    const bare = scripted(old, (x) => x.replace(NONE, (_, ref: string) => `<c:val>${ref.replace(/\$[BC]\$/gu, "$H$")}`));
    const both = "Write its figures into both (python-pptx: `chart.replace_data`), or take the chart out if they were meant to go.";
    expect(await said(bare, old)).toEqual([`${CHART}it draws nothing: neither it nor its data sheet holds a figure. ${both}`]);
    const marked = (high: number): string => {
      const file = copied(bare, "Marked.pptx");
      const xfrm = `<a:xfrm><a:off x="1828800" y="1828800"/><a:ext cx="4572000" cy="${Math.round(high * 914400)}"/></a:xfrm>`;
      const mark = `<p:sp><p:nvSpPr><p:cNvPr id="90" name="Mark"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:p><a:r><a:t>Withheld until the vote</a:t></a:r></a:p></p:txBody></p:sp>`;
      writeFileSync(file, withPart(new Uint8Array(readFileSync(file)), "ppt/slides/slide1.xml", (x) => x.replace("</p:spTree>", `${mark}</p:spTree>`)));
      return file;
    };
    expect((await said(marked(2.5), old)).filter((l) => l.includes("draws nothing"))).toEqual([]);
    expect((await said(marked(0.4), old)).filter((l) => l.includes("draws nothing"))).toHaveLength(1);
  });

  it("says nothing of one whose data sheet says the same words in place of every figure", async () => {
    const old = await nets();
    const empty = scripted(old, (x) => x.replace(NONE, "<c:val>$1"));
    const held = (...words: readonly string[]): string => {
      const file = copied(empty, "Held.pptx");
      let k = 0;
      writeFileSync(file, withChartSheet(new Uint8Array(readFileSync(file)), (x) =>
        x.replace(/<c r="([BC][2-9])"[^>]*>\s*<v>[^<]*<\/v>\s*<\/c>/gu, (_, at: string) => `<c r="${at}" t="inlineStr"><is><t>${words[k++ % words.length] ?? ""}</t></is></c>`)));
      return file;
    };
    expect(await said(held("[Withheld: 14(b)]"), old)).toEqual([]);
    expect(await said(held("Withheld", "12 nets"), old)).toEqual([expect.stringContaining("neither it nor its data sheet holds a figure")]);
    expect(await said(held("41"), old)).toEqual([expect.stringContaining("neither it nor its data sheet holds a figure")]);
  });

  it("names a series' name whose cell in its data sheet is empty, with the cell to write it into", async () => {
    const old = await nets();
    const nameless = (file: string, which: RegExp): string => scripted(file, (x) => x.replace(which, (tx) => tx.replace(/\$[BC]\$1</u, "$H$1<")));
    expect(await said(nameless(old, /<c:tx><c:strRef>.*?<\/c:tx>/su), old)).toEqual([
      `${CHART}it draws "Spring" where its own data sheet holds nothing (H1), and changes as soon as somebody opens its data. Write it into H1 of the data sheet too, as the chart has it (or both in one: python-pptx \`chart.replace_data\`).`,
    ]);
    const both = nameless(old, /<c:tx><c:strRef>.*?<\/c:tx>/gsu);
    expect(await said(both, old)).toEqual([expect.stringContaining("holds nothing (H1), and 1 more unlike it, and changes as soon as somebody opens its data. Write the names into the data sheet too, as the chart has them (")]);
    expect(await said(both, copied(both, "Was.pptx"))).toEqual([]);
  });

  it("names a figure its own data sheet has otherwise, and not one rounded", async () => {
    const old = await nets();
    expect(await said(old)).toEqual([]);
    const changed = scripted(old, (x) => x.replace("<c:v>44</c:v>", "<c:v>58</c:v>"));
    expect(await said(changed, old)).toEqual([`${CHART}it draws 58 for "Mole" where its own data sheet holds 44 (B3), and changes as soon as somebody opens its data. ${BOTH}`]);
    expect(await said(scripted(old, (x) => x.replace("<c:v>44</c:v>", "<c:v>44.00001</c:v>")), old)).toEqual([]);
  });

  it("names the alt text of a chart that still gives the values it drew before, and not one written for those it draws", async () => {
    const old = await nets();
    const alt = "Nets mended: Slip 41, Mole 44 and Dock 47 in spring, on 3 quays";
    const told = (file: string, words: string): string => {
      const frame = (x: string): string => x.replace(/(<p:nvGraphicFramePr>\s*<p:cNvPr)([^>]*?)(\/?>)/u, (_, open: string, attrs: string, end: string) => `${open}${attrs.replace(/ descr="[^"]*"/u, "")} descr="${words}"${end}`);
      writeFileSync(file, withPart(new Uint8Array(readFileSync(file)), "ppt/slides/slide1.xml", frame));
      return file;
    };
    const was = told(copied(old, "Was.pptx"), alt);
    const next = (words: string): string => told(scripted(old, (x) => x.replace("<c:v>41</c:v>", "<c:v>52</c:v>").replace("<c:v>47</c:v>", "<c:v>58</c:v>")), words);
    const alts = async (now: string): Promise<string[]> => (await said(now, was)).filter((l) => l.includes("alt text"));
    expect(await alts(next(alt))).toEqual([
      `${CHART}its alt text still gives "41" and "47", which the chart drew before and draws no longer. Say in the alt text what the chart draws now: it is all that somebody who hears the slide is told of it.`,
    ]);
    expect(await alts(next("Nets mended: Slip 52, Mole 44 and Dock 58 in spring, on 3 quays"))).toEqual([]);
    expect(await alts(copied(was, "Same.pptx"))).toEqual([]);
    // "£41.00" is written to the penny: 41.3 is no other way to say it, as it would be of "41".
    const priced = "Nets mended: Slip £41.00 and Mole £44.00 in spring";
    const [cheap, dear] = [told(copied(old, "Cheap.pptx"), priced), told(scripted(old, (x) => x.replace("<c:v>41</c:v>", "<c:v>41.3</c:v>")), priced)];
    expect((await said(dear, cheap)).filter((l) => l.includes("alt text"))).toEqual([expect.stringContaining('its alt text still gives "£41.00", which')]);
  });

  it("names a legend said to lie over the plot, and not one with a place or one of which nothing is said", async () => {
    const old = await nets();
    const on = (x: string): string => x.replace(/(<c:legend>.*?)<c:overlay val="0"\/>/su, "$1<c:overlay/>");
    expect(await said(scripted(old, on), old)).toEqual([
      `${CHART}its legend is drawn over the plot. Take \`c:overlay\` off its legend, which then stands beside the plot (python-pptx: \`legend.include_in_layout = False\`).`,
    ]);
    const layout = '<c:layout><c:manualLayout><c:x val="0.7"/><c:y val="0.1"/></c:manualLayout></c:layout>';
    expect(await said(scripted(old, (x) => on(x).replace(/(<c:legend>.*?)<c:overlay\/>/su, `$1${layout}<c:overlay/>`)), old)).toEqual([]);
    const bare = scripted(old, (x) => x.replace(/(<c:legend>.*?)<c:overlay val="0"\/>/su, "$1"));
    expect(await said(bare, old)).toEqual([]);
  });

  it("names values that print over each other on its bars, with the size at which they stand clear", async () => {
    const old = await nets("bar", ["Slip", "Mole", "Dock", "Weir", "Lock", "Ford", "Pier", "Staithe"]);
    const labelled = (pt: number): string => scripted(old, (x) => relabelled(x, pt));
    expect(await said(labelled(24), old)).toEqual([expect.stringMatching(/^- slide 1, the chart "Nets mended": the values on its bars print over each other, at 24 pt\. Set them at (?:8|9|1\d)(?:\.5)? pt, where each stands clear\.$/u)]);
    expect(await said(labelled(8), old)).toEqual([]);
  });

  it("is silent of bars laid over each other where a row has one value alone, as one bar in another colour is drawn, or two far apart", async () => {
    const quays = ["Slip", "Mole", "Dock", "Weir", "Lock"];
    const old = await nets("bar", quays, { Spring: [41, 12, 37, 29, 18], Autumn: [40, 38, 36, 28, 17] });
    // The second series keeps its value for "Mole", and those `both` names; the first has none there, unless named.
    const laid = (both: readonly number[]) => (x: string): string => {
      let k = -1;
      const own = relabelled(x, 20).replace(/<c:val>.*?<\/c:val>/gsu, (v) => {
        k++;
        return v.replace(/<c:pt idx="(\d+)">.*?<\/c:pt>/gsu, (pt, i: string) => ((k === 0) !== (i === "1") || both.includes(Number(i)) ? pt : ""));
      });
      return own.replace(/<c:overlap val="[^"]*"\/>/u, "").replace(/(<c:gapWidth val="\d+"\/>)/u, '$1<c:overlap val="100"/>');
    };
    // Its data sheet keeps every figure, which is named of its own.
    const over = async (both: readonly number[]): Promise<string[]> => (await said(scripted(old, laid(both)))).filter((l) => l.includes("print over"));
    expect(await over([])).toEqual([]);
    expect(await over([1])).toEqual([]);
    expect(await over([0])).toEqual([expect.stringContaining("the values on its bars print over each other, at 20 pt. ")]);
  });

  it("is silent of columns whose values are high and near each other, which stand apart on the scale a viewer cuts for them", async () => {
    const quays = ["Slip", "Mole", "Dock", "Weir", "Lock", "Ford"];
    const high = await nets("column", quays, { Spring: [1250, 1290, 1210, 1280, 1220, 1270], Autumn: [1200, 1240, 1260, 1230, 1275, 1215] });
    expect(await said(scripted(high, (x) => relabelled(x, 20)), high)).toEqual([]);
    const near = await nets("column", quays, { Spring: [1250, 1290, 1210, 610, 1220, 1270], Autumn: [1240, 1280, 1200, 600, 1210, 1260] });
    expect(await said(scripted(near, (x) => relabelled(x, 20)), near)).toEqual([expect.stringContaining("the values on its bars print over each other, at 20 pt. ")]);
  });

  it("names two lines' values that print over each other, with the line whose labels go above, and not once they stand so", async () => {
    const old = await nets("line", ["Slip", "Mole", "Dock"], { Spring: [41, 71, 100], Autumn: [40, 70, 99] });
    expect(await said(scripted(old, (x) => relabelled(x, 14)), old)).toEqual([
      `${CHART}the labels on its lines print over each other, at 14 pt: 41 and 40 for "Slip", and 2 pairs more. Put the labels of "Spring" above its line and those of "Autumn" below its own.`,
    ]);
    expect(await said(scripted(old, (x) => relabelled(x, 14, ["t", "b"])), old)).toEqual([]);
    const far = await nets("line", ["Slip", "Mole", "Dock"], { Spring: [41, 71, 101], Autumn: [11, 31, 58] });
    expect(await said(scripted(far, (x) => relabelled(x, 14)), far)).toEqual([]);
  });

  it("names thin slices' labels that print over each other, and not those the program places or of even slices", async () => {
    const old = await nets("pie", ["Slip", "Mole", "Dock", "Weir", "Lock"], { Spring: [4100, 3000, 26, 25, 24] });
    const line = `${CHART}the labels on its slices print over each other, at 14 pt: 26 for "Dock" and 25 for "Weir", and 2 pairs more. Join its smallest slices into one, or let the program place the labels (\`c:dLblPos\` bestFit), which moves them apart where it can.`;
    expect(await said(scripted(old, (x) => relabelled(x, 14, ["inEnd"])), old)).toEqual([line]);
    expect(await said(scripted(old, (x) => relabelled(x, 14, ["bestFit"])), old)).toEqual([]);
    const even = await nets("pie", ["Slip", "Mole", "Dock"], { Spring: [41, 30, 36] });
    expect(await said(scripted(even, (x) => relabelled(x, 14, ["inEnd"])), even)).toEqual([]);
  });

  it("names what its labels show beside each value, as they leave it unsaid", async () => {
    const old = await nets();
    const bare = (x: string): string => x.replace(/<c:dLbls>.*?<\/c:dLbls>/gsu, '<c:dLbls><c:showVal val="1"/></c:dLbls>');
    expect(await said(scripted(old, bare), old)).toEqual([
      `${CHART}its labels show the series' name, the category and the legend's key beside each value, as LibreOffice draws what a file leaves unsaid. Set \`showSerName\`, \`showCatName\`, \`showLegendKey\` and \`showPercent\` to False in its data labels.`,
    ]);
  });

  it("names an axis title given no size, so that it draws at the chart's own, where that is far too large for the chart", async () => {
    // As a script leaves it that sizes the labels alone: the chart says 18 pt for its texts, the axes' labels 10 pt.
    const titled = (words: string, props = "", all = 1800) => (x: string): string => {
      const title = `<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:rPr lang="en-GB"${props}/><a:t>${words}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>`;
      const whole = x.lastIndexOf("<c:txPr>");
      return (x.slice(0, whole) + x.slice(whole).replace(/ sz="\d+"/u, ` sz="${all}"`)).replace(/<c:axPos val="b"\/>/u, (at) => at + title);
    };
    const small = await nets("column", undefined, { Spring: [41, 44, 47] }, "w 3.40 h 2.40");
    const large = await nets();
    expect(await said(scripted(small, titled("Quay and slip")), small)).toEqual([
      `${CHART}the axis title "Quay and slip" states no size and is drawn at 18 pt, far larger than the chart's other words. Give it the size of the axis's own labels.`,
    ]);
    expect(await said(scripted(small, titled("Quay and slip", ' sz="1000"')), small)).toEqual([]);
    expect(await said(scripted(small, titled("Quay and slip", "", 1000)), small)).toEqual([]);
    expect(await said(scripted(large, titled("Quay and slip")), large)).toEqual([]);
    expect(await said(scripted(large, titled("Quays from the north end of the harbour to the south, each with the nets its own crews mended")), large)).toEqual([expect.stringContaining("is drawn at 18 pt, longer than the chart is wide. ")]);
  });

  it("names the names along an axis that print on bars below zero, and not at the low end, under a line or beside a bar", async () => {
    const rows = { Spring: [41, 44, 47], Autumn: [40, 43, 46] };
    const fix = "Put the axis's names at the low end of the scale (python-pptx: `chart.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW`).";
    const lines = async (now: string, old: string | null = null): Promise<string[]> => (await said(now, old)).filter((l) => l.includes("below zero"));
    /** The chart with "Slip" and `more` below zero, its names where the file does not say, or as `where` puts them. */
    const below = async (kind: string, series: Readonly<Record<string, readonly number[]>>, where = "", edit = (x: string): string => x): Promise<string[]> => {
      const old = await nets(kind, undefined, series);
      return lines(scripted(old, (x) => edit(x.replace(/<c:tickLblPos val="\w+"\/>/gu, where))));
    };
    expect(await below("column", { Spring: [-12, 44, 47] })).toEqual([`${CHART}the name "Slip" along its axis prints on its bar, which goes below zero. ${fix}`]);
    expect(await below("bar", { Spring: [-12, 44, -20], Autumn: [-9, 40, 30] })).toEqual([`${CHART}the names "Slip" and "Dock" along its axis print on their bars, which go below zero. ${fix}`]);
    expect(await below("column", rows)).toEqual([]);
    expect(await below("column", { Spring: [-1, 44, 47] })).toEqual([]);
    expect(await below("line", { Spring: [-12, 44, 47] })).toEqual([]);
    expect(await below("column", { Spring: [-12, 44, 47] }, '<c:tickLblPos val="low"/>')).toEqual([]);
    // Of three bars side by side the name is under the middle one.
    expect(await below("column", { ...rows, Winter: [-12, 20, 30] })).toEqual([]);
    // The axis across may stand at the low end itself.
    expect(await below("column", { Spring: [-12, 44, 47] }, "", (x) => x.replace(/(<c:catAx>.*?)<c:crosses val="autoZero"\/>/su, '$1<c:crosses val="min"/>'))).toEqual([]);
    const old = scripted(await nets("column", undefined, { Spring: [-12, 44, 47] }), (x) => x.replace(/<c:tickLblPos val="\w+"\/>/gu, ""));
    expect(await lines(scripted(old, (x) => x.replace("<c:v>44</c:v>", "<c:v>45</c:v>")), old)).toEqual([]);
  });

  it("names a figure past the end its scale was given, and what a stack comes to past it", async () => {
    const old = await nets();
    const to = (max: number, edit = (x: string): string => x): string =>
      scripted(old, (x) => edit(x.replace(/<c:max val="[^"]*"\/>/gu, "").replace(/(<c:valAx>.*?)<\/c:scaling>/su, `$1<c:max val="${max}"/></c:scaling>`)));
    expect(await said(to(60), old)).toEqual([]);
    expect(await said(to(44), old)).toEqual([`${CHART}its scale ends at 44, and 47 for "Dock" lies above it, cut off there. Let its scale end above 47, or take the end set by hand off.`]);
    const stacked = (x: string): string => x.replace(/<c:grouping val="\w+"\/>/u, '<c:grouping val="stacked"/>');
    expect(await said(to(60, stacked), old)).toEqual([expect.stringMatching(/^- slide 1, the chart "Nets mended": its scale ends at 60, and \d of its stacks lie above it, cut off there, the highest \d\d for "\w+"\. Let its scale end above \d\d, or take the end set by hand off\.$/u)]);
  });
});

it("ao check of a deck saved as it was says nothing of its charts", async () => {
  const old = await nets();
  const same = copied(old, "Same.pptx");
  copyFileSync(old, same);
  expect(await said(same, old)).toEqual([]);
});
