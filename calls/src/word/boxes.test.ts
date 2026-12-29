// What of a Word file's text is an object: text boxes, check boxes and pictures, as their lines show them, and what of
// them a save changes.
import { expect, it } from "vitest";
import { control, older, para, partOf, picture, run, textBox, tick, word } from "../testing/word.ts";
import { cell, file, grid, itemOf, lines, p, saved, under, written } from "../testing/word-folder.ts";

const box = (...words: readonly string[]): string => textBox(words.map((w) => para(run(w))).join(""));
const boxed = file(p("Words."), para(run("Above.") + box("Ring the bell.", "Then wait.")), para(box("Alone.")), p("One", itemOf(1)), para(run("Two") + box("In an item."), { props: itemOf(1) }), p("End."));
const AT = 2;
const pictured = (n: number, alt: string): string => para(picture.replace(/<wp:docPr [^>]*>/u, `<wp:docPr id="${n}" name="Picture ${n}" descr="${alt}"/>`));

it("a text box's words stand on a line of their own under its paragraph's, each paragraph in quotes", async () => {
  expect(await lines(boxed)).toEqual(["Words.", "Above.", '⟦text box: "Ring the bell." · "Then wait."⟧', '⟦text box: "Alone."⟧', "- ⟨•⟩ One", "- ⟨•⟩ Two", '⟦text box: "In an item."⟧', "End."]);
  expect((await lines(file(p("Words."), grid("", cell("Oak") + `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(box("In a cell."))}</w:tc>`), p("End."))))[2]).toBe('| Oak | ⟦text box: "In a cell."⟧ |');
});

it("words changed in its quotes are changed in the box, in both forms the file holds it in, and tracked where asked", async () => {
  const direct = await saved(boxed, written(["Ring the bell", "Ring it twice"]));
  expect(direct.lines[AT]).toBe('⟦text box: "Ring it twice." · "Then wait."⟧');
  expect(direct.xml().match(/Ring it twice/gu)).toHaveLength(2);
  const tracked = await saved(boxed, written(["Ring the bell", "Ring it twice"]), { tracked: true });
  expect(tracked.lines.slice(AT, AT + 3)).toEqual(['⟦text box: "Ring it twice." · "Then wait."⟧', expect.stringMatching(/↳ your pending deletion, .*"the bell"/u), expect.stringMatching(/↳ your pending insertion, .*"it twice"/u)]);
});

it("a paragraph typed in its quotes is one more of the box", async () => {
  const s = await saved(boxed, written(['"Then wait."', '"Then wait." "Then go."']));
  expect(s.xml().match(/<w:p>(?:(?!<\/w:p>).)*Then go\./gu)).toHaveLength(2);
});

it("a text box taken out with its line, or given another name, is refused with its line as it was", async () => {
  for (const [what, typed] of [
    ["taken out with its line", (all: string[]) => all.filter((l) => !l.includes("Alone."))],
    ["given another name", written(["⟦text box: \"Alone", "⟦big box: \"Alone"])],
  ] as const) {
    const s = await saved(boxed, typed);
    expect([s.outcome, s.problems.map((x) => x.instead)], what).toEqual(["refused", [expect.stringMatching(/^\{\w{6}\} ⟦text box: "Alone\."⟧$/u)]]);
  }
});

it("a line typed beside or under a text box stands under it, an item in the same list, and its words are not in the box", async () => {
  for (const [what, after, typed, at, notes] of [
    ["between a paragraph's words and its box", "} Above.", "Typed.", 3, ["past_object"]],
    ["under a box", "Then wait.", "Typed.", 3, []],
    ["under a box on a paragraph of its own", "Alone.", "Typed.", 4, []],
    ["between an item and its box", "⟩ Two", "- Three", 7, ["past_object"]],
    ["under an item's box", "In an item.", "- Three", 7, []],
  ] as const) {
    const s = await saved(boxed, under(after, typed));
    expect(s.lines, what).toEqual((await lines(boxed)).toSpliced(at, 0, typed.replace("- ", "- ⟨•⟩ ")));
    expect(s.notes, what).toEqual(notes);
    expect(s.xml().match(/<w:txbxContent>/gu), what).toHaveLength(6);
  }
});

it("a check box shows whether it is ticked, and a tick typed there sets it, in a control and in an older field", async () => {
  const form = file(para(control(3, run("☐"), { kind: tick(false) }) + run(" Paid")), para(older("Kept", "FORMCHECKBOX", "<w:checkBox><w:sizeAuto/><w:default w:val=\"0\"/></w:checkBox>", "") + run(" Kept")), p("End."));
  expect(await lines(form)).toEqual(["⟦check box ☐⟧ Paid", "⟦check box ☐⟧ Kept", "End."]);
  const s = await saved(form, written(["☐", "☒"]));
  expect(s.lines).toEqual(["⟦check box ☒⟧ Paid", "⟦check box ☒⟧ Kept", "End."]);
  expect(s.xml()).toMatch(/<w14:checked w14:val="1"\/>.*<w:t[^>]*>☒<.*<w:checked w:val="1"\/>/su);
});

it("a picture's line shows its alt text, a long one's start; words typed there are the picture's, and a … left keeps the rest", async () => {
  const long = `The old slipway, ${"with a boat on each cradle, ".repeat(6)}at low tide`;
  const from = word([pictured(1, long), pictured(2, "shed.png"), p("End.")].join(""), { image: "<svg/>" });
  const [first = "", second] = await lines(from);
  expect([second, /alt text "(.*)…"⟧$/u.exec(first)?.[1]]).toEqual(['⟦picture "Picture 2", alt text "shed.png"⟧', long.slice(0, first.lastIndexOf("…") - first.indexOf("The old"))]);
  const s = await saved(from, written(["The old", "The new"], ["shed.png", 'The "long" shed & doors']));
  expect([...partOf(s.file).matchAll(/<wp:docPr [^>]*descr="([^"]*)"/gu)].map((m) => m[1])).toEqual([long.replace("old", "new"), "The &quot;long&quot; shed &amp; doors"]);
});
