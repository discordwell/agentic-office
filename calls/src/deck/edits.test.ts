// Edits of a deck beside one another in one call, and those that ask for a look: each does what it says whatever stands
// beside it, two that contradict one another are refused, and the answer credits each difference to the edit that made it.
import { expect, test } from "vitest";
import { change, type DeckEdit } from "../index.ts";
import { book } from "../testing/book.ts";
import { commented, content, deckOf, harbour, partsOf, textBox, title, withPart } from "../testing/deck.ts";
import { BY, changed, differing, lineWith, reading, refusal, said, textsOn } from "../testing/edits.ts";

const cellOf = async (file: Uint8Array, row: string, column: number): Promise<string> => (await lineWith(file, `| ${row} |`)).cells?.[column]?.cell ?? "";
const rowsOf = async (file: Uint8Array): Promise<string[]> => (await reading(file)).lines.filter((l) => l.kind === "row").map((l) => l.text);
const codes = async (file: Uint8Array, edits: readonly DeckEdit[]): Promise<unknown> => {
  const r = await change(file, edits, BY);
  return r.ok ? "written" : r.refused.map(({ edit, code }) => `${edit} ${code}`);
};

test("columns that one call takes out and puts in are those its cells name, wherever the edits before have left them", async () => {
  const file = harbour();
  const [boat, first] = [await cellOf(file, "Gig", 0), await cellOf(file, "Gig", 1)];
  expect(await rowsOf((await changed(file, [{ removeColumn: boat }, { removeColumn: first }])).file)).toEqual(["| 2027 |", "| 124 |", "| 185 |"]);
  const put = await changed(file, [{ columnAfter: boat, values: ["Crew", "2", "3"] }, { removeColumn: first }]);
  expect(await rowsOf(put.file)).toEqual(["| Boat | Crew | 2027 |", "| Gig | 2 | 124 |", "| Yawl | 3 | 185 |"]);
  expect(await codes(file, [{ removeColumn: first }, { removeColumn: await cellOf(file, "Yawl", 1) }])).toEqual(["1 line_named_twice"]);
});

test("a box takes a place and words in one call, in either order, on a slide like another one too", async () => {
  const file = harbour();
  const l = await lineWith(file, "Counted at the gate");
  const place: DeckEdit = { line: l.line, box: [72, 300, 200, 40] };
  const now = "text box · x 1.00 y 4.17 w 2.78 h 0.56: Counted twice";
  for (const words of [{ line: l.line, words: "Counted twice" }, { line: l.line, text: l.text.replace("at the gate", "twice") }])
    for (const edits of [[place, words], [words, place]]) {
      const done = await changed(file, edits);
      // Each by itself, so that each can be taken back: the words, and the place.
      expect(said(done)).toEqual([
        { kind: "place", slide: 3, was: l.text, now, edit: edits.indexOf(place) },
        { kind: "text", slide: 3, was: l.text, now, edit: edits.indexOf(words) },
      ]);
      expect(done.notes).toEqual([]);
    }
  const own = await lineWith(file, "Visitors");
  const slide = (await reading(file)).lines.find((x) => x.kind === "slide" && x.slide === own.slide)?.line ?? "";
  expect(await textsOn((await changed(file, [{ like: slide, after: slide, edits: [place, { line: l.line, words: "Counted twice" }] }])).file, 4)).toContain(now);
});

test("a table's columns come, go and change by name, its cells each by itself, and looks say what of them changed", async () => {
  const file = harbour();
  const [head, gig] = [await lineWith(file, "| Boat |"), await lineWith(file, "| Gig |")];
  const [boat = "", first = "", second = ""] = (gig.cells ?? []).map((c) => c.cell);
  const done = await changed(file, [{ columnAfter: first, values: ["Crew", "2", "3"] }, { removeColumn: boat }, { cell: second, value: "**125**" }, { cell: first, value: "121" }]);
  expect(await rowsOf(done.file)).toEqual(["| 2026 | Crew | 2027 |", "| 121 | 2 | \\*\\*125\\*\\* |", "| 180 | 3 | 185 |"]);
  expect([done.changes.every((c) => c.edit !== undefined), done.notes]).toEqual([true, []]);
  const one = await changed(file, [{ removeColumn: boat }, { cell: second, value: "125" }]);
  expect(one.changes.map((c) => [c.kind, c.was, c.now, c.cell !== undefined, c.oldLine, c.edit])).toEqual([["text", "124", "125", true, gig.line, 1], ["removed", "| Boat | Gig | Yawl |", null, false, head.under, 0]]);
  const box = await lineWith(file, "Counted at the gate");
  const looks = await changed(file, [{ line: box.line, text: box.text.replace(": Counted", " · text 24 pt · centered: Counted") }]);
  expect(looks.changes.map((c) => [c.kind, c.what, c.edit])).toEqual([["format", "left → centered, 18 pt → 24 pt", 0]]);
});

test("rows and columns that come and go in one call fit one another, in either order", async () => {
  const file = harbour();
  const [gig, yawl] = [await lineWith(file, "| Gig |"), await lineWith(file, "| Yawl |")];
  const first = gig.cells?.[1]?.cell ?? "";
  const edits: DeckEdit[] = [{ after: yawl.line, text: "| Skiff | 90 | 95 |" }, { columnAfter: first, values: ["Crew", "2", "3"] }, { remove: gig.line }];
  for (const some of [edits, edits.toReversed()]) {
    const done = await changed(file, some);
    expect(await rowsOf(done.file)).toEqual(["| Boat | 2026 | Crew | 2027 |", "| Yawl | 180 | 3 | 185 |", "| Skiff | 90 |  | 95 |"]);
    expect(done.notes).toEqual([]);
  }
  const both = await changed(file, [{ remove: gig.line }, { cell: yawl.cells?.[1]?.cell ?? "", value: "181" }]);
  expect(said(both)).toEqual(expect.arrayContaining([{ kind: "removed", slide: 2, was: gig.text, now: null, edit: 0 }, { kind: "text", slide: 2, was: "180", now: "181", edit: 1 }]));
});

test("a look given to a list is its own edit's beside other words, and a size that its levels have already is no fault", async () => {
  const file = harbour();
  const [list, fees] = [(await reading(file)).lines.find((l) => l.text.startsWith("content")), await lineWith(file, "Fees rise")];
  const done = await changed(file, [{ line: list?.line ?? "", text: `${list?.text ?? ""} · centered` }, { line: fees.line, words: "Fees fall" }]);
  expect(done.changes.filter((c) => c.kind === "format").every((c) => c.edit === 0)).toBe(true);
  expect(done.changes.filter((c) => c.kind === "text").map((c) => c.edit)).toEqual([1]);
  for (const size of [18, 20, 24, 28]) await changed(file, [{ line: list?.line ?? "", text: `${list?.text ?? ""} · text ${size} pt` }]);
});

test("two edits that contradict one another are refused, whichever stands first", async () => {
  const file = harbour();
  const [row, cell, below, box] = [await lineWith(file, "| Gig |"), await cellOf(file, "Gig", 1), await cellOf(file, "Yawl", 1), await lineWith(file, "Counted at the gate")];
  const slide = (await reading(file)).lines.find((l) => l.kind === "slide" && l.slide === 3)?.line ?? "";
  const pairs: readonly (readonly [DeckEdit, DeckEdit])[] = [
    [{ cell, value: "1" }, { remove: row.line }],
    [{ cell, value: "1" }, { removeColumn: below }],
    [{ cell, value: "1" }, { line: row.line, text: "| Gig | 2 | 124 |" }],
    [{ line: box.line, words: "Counted twice" }, { remove: slide }],
    [{ line: box.line, words: "Counted twice" }, { line: box.line, text: "text box: Not counted" }],
  ];
  for (const [a, b] of pairs) for (const edits of [[a, b], [b, a]]) expect(await codes(file, edits)).toEqual([expect.stringMatching(/^1 line_(?:removed|named_twice)$/u)]);
});

test("a cell joined to another one says so, and takes no words that nobody would see", async () => {
  const file = withPart(harbour(), "/ppt/slides/slide2.xml", (xml) => xml.replace(/<a:tc>(.*?<a:t>2026)/u, '<a:tc gridSpan="2">$1').replace(/<a:tc>((?:(?!<a:tc>).)*<a:t>2027)/u, '<a:tc hMerge="1">$1'));
  const cells = (await lineWith(file, "| Boat |")).cells ?? [];
  expect(cells.map((c) => c.joinedTo)).toEqual([undefined, undefined, cells[1]?.cell]);
  expect(await codes(file, [{ cell: cells[2]?.cell ?? "", value: "Unseen" }])).toEqual(["0 merged_cells"]);
});

test("a line that moves by one, or moves and changes, is told once and by its edit", async () => {
  const file = harbour();
  const [fees, last, yawl, head] = [await lineWith(file, "Fees rise"), await lineWith(file, "stays free"), await lineWith(file, "| Yawl |"), await lineWith(file, "| Boat |")];
  const up = await changed(file, [{ move: last.line, after: fees.line }]);
  expect(said(up)).toEqual([{ kind: "moved", slide: 1, was: expect.any(String), now: expect.any(String), edit: 0 }]);
  const both = await changed(file, [{ move: yawl.line, after: head.line }, { cell: yawl.cells?.[1]?.cell ?? "", value: "5" }]);
  expect(both.changes.map((c) => [c.kind, c.was, c.now, c.edit])).toEqual([["moved", "| Yawl | 180 | 185 |", "| Yawl | 5 | 185 |", 0], ["text", "180", "5", 1]]);
  expect([...up.notes, ...both.notes]).toEqual([]);
});

test("a further line in a box of one line is added alone, and is the edit's", async () => {
  const file = harbour();
  const done = await changed(file, [{ after: (await lineWith(file, "Counted at the gate")).line, text: "By two of the crew" }]);
  expect(said(done)).toEqual([{ kind: "added", slide: 3, was: null, now: "By two of the crew", edit: 0 }]);
});

test("plain words keep the look of a line, a raised sign in a word and a bold first letter", async () => {
  const runs = [[{ text: "B", bold: true, size: 28, color: { rgb: "C00000" } }, { text: "oats pay in May" }], [{ text: "All in bold", bold: true }]];
  const file = withPart(deckOf([{ layout: "Title and Content", pieces: [title("Fees", { bold: true }), content([...runs, "Area is 12 m2"])] }]), "/ppt/slides/slide1.xml", (xml) => xml.replace("<a:t>Area is 12 m2</a:t></a:r>", '<a:t>Area is 12 m</a:t></a:r><a:r><a:rPr lang="en-US" baseline="30000"/><a:t>2</a:t></a:r>'));
  const words = async (was: string, now: string): Promise<string | null | undefined> => (await changed(file, [{ line: (await lineWith(file, was)).line, words: now }])).changes[0]?.now;
  expect(await words("**Fees**", "Dues")).toMatch(/: \*\*Dues\*\*$/u);
  expect(await words("All in bold", "All of it in bold today")).toBe("• **All of it in bold today**");
  expect(await words("Area is", "Area is 14 m2 a berth")).toBe("• Area is 14 m<sup>2</sup> a berth");
  expect(await words("oats pay", "Boats pay less")).toBe("• **B**oats pay less");
  // New words, and a new paragraph, stand in the look of the line's words and not in that of its large first letter.
  const l = await lineWith(file, "oats pay");
  for (const edit of [{ line: l.line, words: "Ships pay in June" }, { after: l.line, text: "• Ships pay in June" }]) {
    const xml = partsOf((await changed(file, [edit])).file).get("/ppt/slides/slide1.xml") ?? "";
    expect(/<a:r>(?:(?!<a:r>).)*<a:t>Ships pay in June/u.exec(xml)?.[0]).not.toMatch(/sz=|C00000/u);
  }
});

test("looks are set as facts on a box's line, on a line of spaces too, and one its layout gives already is no fault", async () => {
  const file = deckOf([{ layout: "Title Only", pieces: [title("Berths"), textBox("Source", 3, "Counted at the gate"), textBox("Gap", 4, "   ", { size: 20 })] }]);
  const box = await lineWith(file, "Counted at the gate");
  const gap = await lineWith(file, "text 20 pt");
  const done = await changed(file, [
    { line: box.line, text: box.text.replace(": Counted", " · text 24 pt · centered · fill FFE699: Counted") },
    { line: gap.line, text: gap.text.replace("20 pt", "24 pt") },
  ]);
  expect(done.changes.map((c) => [c.kind, c.edit])).toEqual([["format", 0], ["format", 0], ["format", 1]]);
  expect((await reading(done.file)).lines.map((l) => l.text)).toEqual(expect.arrayContaining([expect.stringContaining("text 24 pt · centered"), gap.text.replace("20 pt", "24 pt")]));
  expect(partsOf(done.file).get("/ppt/slides/slide1.xml")).toMatch(/FFE699.*algn="ctr".*sz="2400".*sz="2400"/su);
  const head = await lineWith(file, "Berths");
  expect(await codes(file, [{ line: head.line, text: head.text.replace(": Berths", " · left-aligned: Berths") }])).toBe("written");
});

test("a line put further in that has an edge of its own goes in with it", async () => {
  const file = withPart(harbour(), "/ppt/slides/slide1.xml", (xml) => xml.replace(/<a:p>(?:<a:pPr\/>)?(<a:r>(?:(?!<a:r>).)*<a:t>Fees rise)/u, '<a:p><a:pPr marL="300000" indent="-300000"/>$1'));
  const fees = await lineWith(file, "Fees rise");
  const done = await changed(file, [{ line: fees.line, text: `  ${fees.text}` }]);
  const pPr = /<a:pPr[^>]*>(?=(?:<\/a:pPr>)?<a:r>(?:(?!<a:r>).)*<a:t>Fees rise)/u.exec(partsOf(done.file).get("/ppt/slides/slide1.xml") ?? "")?.[0] ?? "";
  expect(pPr).toContain('lvl="1"');
  expect(Number(/marL="(\d+)"/u.exec(pPr)?.[1])).toBeGreaterThan(300_000);
});

test("one value of a chart drawn in percent is given as the number it is", async () => {
  const file = withPart(
    deckOf([{ layout: "Title Only", pieces: [title("Shares"), { kind: "chart", name: "Shares", box: { x: 914_400, y: 1_828_800, w: 4_572_000, h: 3_657_600 }, chart: 0 }] }], { charts: [{ title: "Shares", categories: ["Q1", "Q2", "Q3"], series: [{ name: "Gigs", values: [0.1, 0.25, 0.4] }] }] }),
    "/ppt/charts/chart1.xml",
    (xml) => xml.replaceAll("<c:formatCode>General</c:formatCode>", "<c:formatCode>0%</c:formatCode>"),
  );
  const { line, chart } = (await reading(file)).lines.find((l) => l.chart !== undefined) ?? {};
  const series = [{ name: "Gigs", values: [0.1, 0.3, 0.4] }];
  const done = await changed(file, [{ ...chart, chart: line ?? "", series }]);
  expect(done.changes.map((c) => c.now)).toEqual([expect.stringContaining('series "Gigs": 10% · 30% · 40%')]);
  // A category may hold the sign that stands between two.
  const named = await changed(file, [{ chart: line ?? "", categories: ["Q1 · 26", "Q2", "Q3"] }]);
  expect((await reading(named.file)).lines.find((l) => l.chart !== undefined)?.chart?.categories).toEqual(["Q1 · 26", "Q2", "Q3"]);
});

test("a new line that begins with the sign its list draws has that bullet, and no letter before its words", async () => {
  const file = withPart(harbour(), "/ppt/slides/slide1.xml", (xml) => xml.replace(/<a:p>(?:<a:pPr\/>)?(<a:r>(?:(?!<a:r>).)*<a:t>Fees rise)/u, '<a:p><a:pPr marL="342900" indent="-342900"><a:buFont typeface="Wingdings"/><a:buChar char="Ø"/></a:pPr>$1'));
  const l = await lineWith(file, "Fees rise");
  expect(l.text).toBe("Ø Fees rise by 3%");
  const done = await changed(file, [{ after: l.line, text: "Ø Dues too" }]);
  expect(done.changes.map((c) => c.now)).toEqual(["Ø Dues too"]);
  expect(partsOf(done.file).get("/ppt/slides/slide1.xml")).toMatch(/<a:buChar char="Ø"\/><\/a:pPr><a:r>(?:(?!<a:r>).)*<a:t>Dues too</u);
});

test("a chart whose figures cannot be written says why", async () => {
  const file = withPart(harbour(), "/ppt/charts/chart1.xml", (xml) => xml.replaceAll("c:barChart>", "c:bubbleChart>"));
  const l = (await reading(file)).lines.find((x) => x.chart !== undefined);
  expect(l?.chart?.readOnly).toContain("bubble");
  expect(await codes(file, [{ chart: l?.line ?? "", series: [{ name: "Boats", values: [1, 2, 3] }] }])).toEqual(["0 chart_fixed"]);
});

test("another image leaves the picture the name it has in the file", async () => {
  const file = harbour();
  const l = await lineWith(file, 'picture "Quay"');
  const done = await changed(file, [{ picture: l.line, bytes: Uint8Array.from(Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAIAAAABCAIAAAB7QOjdAAAAD0lEQVR4nGP4z8DAwPAfAAcAAf9H2ZQAAAAASUVORK5CYII=", "base64")) }]);
  expect(done.changes.map((c) => c.now)).toEqual([expect.stringContaining(l.text)]);
});

test("a line's own form is enough: a kind with words, a dash after its bullet", async () => {
  const file = harbour();
  const head = await lineWith(file, "What changes");
  expect((await changed(file, [{ line: head.line, text: "title: What stays" }])).changes.map((c) => c.now)).toEqual([head.text.replace("What changes", "What stays")]);
  expect((await changed(file, [{ after: (await lineWith(file, "Fees rise")).line, text: "• - and dues" }])).changes.map((c) => c.now)).toEqual(["• - and dues"]);
});

test("words that hold a name to fill in, in any brackets, stand as they are given wherever words go", async () => {
  const file = harbour();
  const { lines } = await reading(file);
  const [fees, box, gig] = [await lineWith(file, "Fees rise"), await lineWith(file, "Counted at the gate"), await lineWith(file, "| Gig |")];
  const chart = lines.find((l) => l.chart !== undefined)?.line ?? "";
  for (const words of ["Dear «Name», come on <Date> to {berth}", "{street} 12", "<br> and * and `x`"]) {
    const edits: DeckEdit[] = [{ line: fees.line, words }, { line: box.line, words }, { cell: gig.cells?.[1]?.cell ?? "", value: words }, { chart, title: words }];
    const now = (await reading((await changed(file, edits)).file)).lines;
    expect([now.filter((l) => l.words === words).length, now.find((l) => l.chart !== undefined)?.chart?.title]).toEqual([2, words]);
    expect(now.flatMap((l) => l.cells ?? []).map((c) => c.text.replaceAll("\\", ""))).toContain(words);
  }
  const row = await changed(file, [{ after: gig.line, text: "| {street} 12 | <Date> | «Fee» |" }]);
  expect((await lineWith(row.file, "«Fee»")).text.replaceAll("\\", "")).toBe("| {street} 12 | <Date> | «Fee» |");
});

test("a box with a comment goes, and the comment stays at the slide with its answer", async () => {
  const file = commented();
  const done = await changed(file, [{ remove: (await lineWith(file, "What changes")).line }]);
  const xml = partsOf(done.file).get("/ppt/comments/modernComment_100_0.xml") ?? "";
  expect(xml).toContain("Is this agreed?");
  expect(xml).toContain("It is agreed");
  expect(xml).toMatch(/<pc:sldMkLst[^>]*><pc:docMk\/><pc:sldMk cId="0" sldId="256"\/><\/pc:sldMkLst><p188:pos x="\d+" y="\d+"\/>/u);
  expect(xml).not.toContain("spMk");
});

test("what cannot be done is refused by its edit with what works in its place, and nothing given makes a call throw", async () => {
  const file = harbour();
  const { lines } = await reading(file);
  const [box, fees] = [await lineWith(file, "Counted at the gate"), await lineWith(file, "Fees rise")];
  const [table, rows] = [lines.find((l) => l.text.startsWith("table"))?.line ?? "", lines.filter((l) => l.kind === "row")];
  expect(await refusal(file, rows.map((r) => ({ remove: r.line })))).toEqual([{ edit: 2, code: "last_row", said: `The table ${table} would have no row left: \`remove\` its own line to take the table out.` }]);
  expect(await refusal(file, [{ line: fees.line, words: "" }])).toEqual([{ edit: 0, code: "words_empty", said: `No words would be left on ${fees.line}: \`remove\` takes the paragraph out.` }]);
  const odd = [null, 7, {}, { line: box.line, box: null }, { line: box.line, words: null }, { like: lines[0]?.line, after: null, edits: [null] }, { chart: lines.find((l) => l.chart)?.line, series: [null] }];
  for (const edit of odd) expect(await codes(file, [edit as unknown as DeckEdit])).toEqual(["0 edit_unread"]);
});

/** The harbour's plan with its chart drawn from a workbook elsewhere: `reloads`, by PowerPoint itself as it opens the deck. */
const linked = (reloads: boolean): Uint8Array => {
  const target = "file:///C:/fees/Boats%202027.xlsx";
  const file = withPart(harbour(), "/ppt/charts/_rels/chart1.xml.rels", (xml) => xml.replace(/Type="[^"]*\/package" Target="[^"]*"/u, `Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="${target}" TargetMode="External"`));
  return withPart(file, "/ppt/charts/chart1.xml", (xml) => xml.replace(/<c:externalData ([^>]*)>.*?<\/c:externalData>/u, `<c:externalData $1><c:autoUpdate val="${reloads ? 1 : 0}"/></c:externalData>`).replaceAll("<c:f>Sheet1!", "<c:f>[1]Sheet1!"));
};

test("a chart of a workbook elsewhere names it, and takes its figures as that workbook has them now", async () => {
  const rows = [["", "Boats", "Guests"], ["Q1", 14, 41], ["Q2", 33, 90], ["Q3", 47, 122]];
  const workbook = book([{ name: "Sheet1", rows }]);
  for (const reloads of [true, false]) {
    const file = linked(reloads);
    const { line = "", chart } = (await reading(file)).lines.find((l) => l.chart !== undefined) ?? {};
    expect(chart?.source).toEqual({ workbook: "file:///C:/fees/Boats 2027.xlsx", cells: ["Sheet1!$B$2:$B$4", "Sheet1!$C$2:$C$4"] });
    expect(chart?.readOnly === null).toBe(!reloads);
    const done = await changed(file, [{ chart: line, workbook }]);
    expect(done.changes.map((c) => [c.kind, c.edit, c.now])).toEqual([
      ["text", 0, 'series "Boats": 14 · 33 · 47 · colour accent1'],
      ["text", 0, 'series "Guests": 41 · 90 · 122 · colour accent2'],
    ]);
    expect(differing(file, done.file)).toEqual(["/ppt/charts/chart1.xml"]);
    expect(await refusal(file, [{ chart: line, workbook: book([{ name: "Fees", rows }]) }])).toMatchObject([{ edit: 0, code: "sheet_missing" }]);
    expect(await refusal(file, [{ chart: line, workbook: harbour() }])).toMatchObject([{ edit: 0, code: "workbook_unread" }]);
  }
  const own = (await reading(harbour())).lines.find((l) => l.chart !== undefined);
  expect([own?.chart?.source, await codes(harbour(), [{ chart: own?.line ?? "", workbook }])]).toEqual([null, ["0 not_linked"]]);
});

test("of several new slides a refusal names the wrong one, wherever it stands, and the others go in without it", async () => {
  const slide = (layout: string, words: string): string => `# slide · layout "${layout}"\ntitle: ${words}`;
  const first = (await reading(harbour())).lines[0]?.line ?? "";
  const good = [{ after: null, text: slide("Title Only", "One") }, { after: first, text: slide("Title Only", "Two") }];
  const wrong = { after: first, text: slide("Titel", "Three") };
  for (const [edits, at] of [[[wrong, ...good], 0], [[good[0], wrong, good[1]], 1], [[...good, wrong], 2]] as const) {
    const given = edits.flatMap((e) => e ?? []);
    const r = await change(harbour(), given, { author: "Ann Lark" });
    expect(r.ok ? [] : r.refused).toMatchObject([{ edit: at, said: expect.stringContaining('No layout is named "Titel"') }]);
    const some = await change(harbour(), given, { author: "Ann Lark", allOrNothing: false });
    expect(some.ok && [some.refused.map((x) => x.edit), some.changes.filter((c) => c.kind === "added").length]).toEqual([[at], 2]);
  }
});
