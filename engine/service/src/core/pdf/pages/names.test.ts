// A script's field names as the result has them: each form of script ao reads names the new names, and a script that
// may name a renamed field any other way is unsure.
import { expect, test } from "vitest";
import { scriptNow } from "./names.ts";

const RENAMES = new Map([
  ["Dunnage", "Dunnage 2"],
  ["Ballast", "Ballast 2"],
  ["Slip", "Slip 3"],
  ["Load 1", "Load 1 2"],
  ["Mate's \"rate\"", "Mate's \"rate\" 2"],
]);

test.each([
  ["a list of names", 'AFSimple_Calculate("SUM", new Array("Dunnage", "Ballast"));', 'AFSimple_Calculate("SUM", new Array("Dunnage 2", "Ballast 2"));'],
  ["names in one string", "AFSimple_Calculate('PRD', 'Dunnage, Tare,Ballast')", "AFSimple_Calculate('PRD', 'Dunnage 2, Tare,Ballast 2')"],
  ["an array written with brackets", 'AFSimple_Calculate("AVG", ["Slip.Mass", "Slip"]);', 'AFSimple_Calculate("AVG", ["Slip 3.Mass", "Slip 3"]);'],
  ["a field looked up", "event.value = this.getField( 'Dunnage' ).value + getField(\"Slip.Mass\").value;", "event.value = this.getField( 'Dunnage 2' ).value + getField(\"Slip 3.Mass\").value;"],
  ["a name with quotes", 'this.getField("Mate\'s \\"rate\\"")', 'this.getField("Mate\'s \\"rate\\" 2")'],
  [
    "simplified field notation",
    '/** BVCALC Dunnage * 2 + Slip.Mass - 2.5 EVCALC **/ event.value = AFMakeNumber(getField("Dunnage").value) * 2 + AFMakeNumber(getField("Slip.Mass").value) - 2.5;',
    '/** BVCALC Dunnage\\ 2 * 2 + Slip\\ 3.Mass - 2.5 EVCALC **/ event.value = AFMakeNumber(getField("Dunnage 2").value) * 2 + AFMakeNumber(getField("Slip 3.Mass").value) - 2.5;',
  ],
  ["a name of its own that only starts alike", 'this.getField("Dunnageage").value', 'this.getField("Dunnageage").value'],
  ["a comment that names a field", "// adds Dunnage\nevent.value = 1;", "// adds Dunnage\nevent.value = 1;"],
])("%s", (_, js, now) => {
  expect(scriptNow(js, RENAMES)).toEqual({ js: now, sure: true });
});

test.each([
  ["a name in a variable", 'var n = "Dunnage"; event.value = this.getField(n).value;'],
  ["a name put together", 'for (var i = 1; i < 3; i++) s += this.getField("Load " + i).value;'],
  ["a list for another function", 'this.resetForm(["Dunnage"]);'],
  ["the start of a name for another function", 'event.value = addRow("Load", 1);'],
  ["a calculation over a variable", 'AFSimple_Calculate("SUM", names);'],
])("is unsure of %s, and leaves it", (_, js) => {
  expect(scriptNow(js, RENAMES)).toEqual({ js, sure: false });
});
