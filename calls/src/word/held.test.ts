// A save that writes some of the lines typed and not others: what waits with what, what the folder keeps of it, and the
// save that writes the rest.
import { expect, it } from "vitest";
import { file, p, saved, under, written } from "../testing/word-folder.ts";

const FERRY = "The ferry leaves at noon and docks again before supper.";
const COAT = "Bring a coat and a flask of tea.";
const log = file(p(FERRY), p(COAT), p("Fares are paid on board."), p("End."));
/** Before a line's words: a style the file has not, for which the line is refused. */
const BAD = "[Nosuch] ";
const PIER = "Fares are paid at the pier.";

it("a line cut in two or joined to the next, of which a part is refused, waits whole: no word is lost or stands twice, and the folder keeps it as typed", async () => {
  const cases: readonly ([string, (ferry: string, coat: string) => string[]])[] = [
    ["whose second half is refused", (ferry, coat) => [ferry.replace(" and docks again before supper.", "."), `${BAD}It docks again before supper.`, coat]],
    ["whose first half is refused", (ferry, coat) => [`${BAD}The ferry leaves at noon.`, ferry.replace("The ferry leaves at noon and docks", "It docks"), coat]],
    ["and the next, made one line that is refused", (ferry) => [`${ferry.slice(0, 9)}${BAD}${FERRY} ${COAT}`]],
  ];
    for (const [what, typed] of cases) {
    let lines: string[] = [];
    const s = await saved(log, ([ferry = "", coat = "", fares = "", ...rest]) => (lines = [...typed(ferry, coat), fares.replace("on board", "at the pier"), ...rest]));
    expect([s.outcome, s.lines], what).toEqual(["partial", [FERRY, COAT, PIER, "End."]]);
    expect(s.left(), what).toEqual(lines.map((l) => l.replace(/^\{\w+\} /u, "")));
    expect(s.problems, what).toHaveLength(1);
  }
});

it("a line beside a refused one that took no words from it is saved", async () => {
  const s = await saved(log, ([ferry = "", ...rest]) => [ferry.replace("noon", "dusk"), `${BAD}Dogs ride free.`, ...rest]);
  expect(s.lines).toEqual([FERRY.replace("noon", "dusk"), COAT, "Fares are paid on board.", "End."]);
});

it("new lines that go in with a refused one wait beside it in their order, all named, and the save that mends it writes them", async () => {
  const s = await saved(log, (all) => under("coat", "One new.", `${BAD}Two new.`, "Three new.")(all).map((l) => l.replace("on board", "at the pier")));
  expect([s.outcome, s.lines]).toEqual(["partial", [FERRY, COAT, PIER, "End."]]);
  expect(s.left().slice(1, 6)).toEqual([COAT, "One new.", `${BAD}Two new.`, "Three new.", PIER]);
  expect(s.told).toMatch(/- body\.md line 4: .*\n.*\n- also left as you wrote them[^\n]*: body\.md lines? 3, 5/u);
  const again = await s.again(written([BAD, ""]));
  expect([again.outcome, again.lines]).toEqual(["applied", [FERRY, COAT, "One new.", "Two new.", "Three new.", PIER, "End."]]);
});

it("two lines typed without a name that are both like one paragraph, apart, are refused, and next to each other are its split", async () => {
  const [north, south] = ["The north pond holds frogspawn in the reeds by the jetty most springs.", "The south pond dries out by midsummer and holds newts only in wet years."];
  const pond = file(p("Pond notes"), p(`${north} ${south}`), p("We clear the duckweed each autumn."));
  const apart = await saved(pond, ([title = "", , last = "", end = ""]) => [title, north, "The lane was cut.", south, last, end]);
  expect(apart.problems.map((x) => x.code)).toEqual(["anchor_dropped"]);
  expect(apart.lines[1]).toBe(`${north} ${south}`);
  const split = await saved(pond, ([title = "", , last = "", end = ""]) => [title, north, south, last, end]);
  expect([split.outcome, split.lines]).toEqual(["applied", ["Pond notes", north, south, "We clear the duckweed each autumn."]]);
});

it("the new notes of a line that is not written wait with it, words and marks, and are made with it", async () => {
  const wrong = '↳ comment on "The ferry": Which?';
  const s = await saved(log, { "body.md": (all) => under("coat", wrong)(written(["noon", "noon[^1]"], ["coat", "coat[^2]"])(all)), "notes.md": "[^1]: Tide book.\n[^2]: Packing list.\n" });
  expect([s.outcome, s.lines.slice(0, 2)]).toEqual(["partial", [FERRY.replace("noon", "noon[^1]"), COAT]]);
  expect([s.left()[1], s.left("notes.md")]).toEqual([COAT.replace("coat", "coat[^2]"), ["[^1]: Tide book.", "[^2]: Packing list."]]);
  expect(s.told).toMatch(/left as you wrote them[^\n]*notes\.md line 2/u);
  const again = await s.again((all) => all.filter((l) => l !== wrong));
  expect([again.outcome, again.lines[1], again.left("notes.md")]).toEqual(["applied", COAT.replace("coat", "coat[^2]"), ["[^1]: Tide book.", "[^2]: Packing list."]]);
});

it("lines whose names are typed so that nothing reads them wait where they stand, among the new ones, while another file is saved", async () => {
  const s = await saved(log, {
    "body.md": (all) => [...all.slice(0, 3).map((l) => l.replace(/^(\{\w+\}) /u, "$1")), "[Letter portrait · margins 72 pt] ⟦section break · next page⟧", "Rope practice moves to the crypt.", ...all.slice(3)],
    "header-footer.md": (all) => [...all, "[section 1 · footer] Pier notes"],
  });
  expect([s.outcome, s.lines]).toEqual(["partial", [FERRY, COAT, "Fares are paid on board.", "End."]]);
  expect(s.left().slice(0, 6)).toEqual([FERRY, COAT, "Fares are paid on board.", "[Letter portrait · margins 72 pt] ⟦section break · next page⟧", "Rope practice moves to the crypt.", "End."]);
});

it("a line that another line's name stands in holds both, and neither is written or deleted", async () => {
  const s = await saved(log, ([ferry = "", coat = "", ...rest]) => [`${ferry} ${coat}`, ...written(["on board", "at the pier"])(rest)]);
  expect([s.outcome, s.problems.map((x) => x.code), s.lines]).toEqual(["partial", ["line_unparsed"], [FERRY, COAT, PIER, "End."]]);
});

it("a line named as no line of the file is refused, one that names a line twice is a new line, and lines without a name are found by their words", async () => {
  expect((await saved(log, written([/^\{\w+\} Fares/u, "{zzzzzz} Fares"]))).problems.map((x) => x.code)).toEqual(["anchor_unknown"]);
  const twice = await saved(log, ([ferry = "", ...rest]) => [ferry, ferry.replace("noon", "dusk"), ...rest]);
  expect([twice.lines.slice(0, 3), twice.notes]).toEqual([[FERRY, FERRY.replace("noon", "dusk"), COAT], ["anchor_twice_repaired"]]);
  const bare = await saved(log, (all) => all.map((l) => l.replace(/^\{\w+\} /u, "").replace("on board", "at the pier")));
  expect([bare.lines, new Set(bare.notes)]).toEqual([[FERRY, COAT, PIER, "End."], new Set(["anchor_restored"])]);
  expect(bare.told).toContain('"on board" → "at the pier"');
});

it("a size, a gap or an indent that no file holds is refused with the bound it breaks, and the save's other lines are written", async () => {
  for (const [look, bound] of [
    ["Arial 1700 pt", "1638 pt or less"],
    ["Arial 0.1 pt", "1 pt or more"],
    ["2000 pt before", "1584 pt or less"],
    ["line 200", "132 or less"],
    ["indent 2000 pt", "1584 pt or less"],
  ] as const) {
    const s = await saved(log, written([/\} Bring/u, `} [${look}] Bring`], ["on board", "at the pier"]));
    expect([s.outcome, s.lines], look).toEqual(["partial", [FERRY, COAT, PIER, "End."]]);
    expect(s.told, look).toContain(bound);
  }
});
