// ao check on a workbook that a program saved again: a table whose style it dropped, and LibreOffice's words for an
// error typed where a formula or a value was, cells in a serif it put in, and errors where it could not work a formula
// out; and nothing of a table that never had a style or whose rows the change filled itself, or of a list of such words.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { editedPart } from "./testing/book-part.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies, written } from "./testing/files.ts";
import { bookBytes } from "../../engine/service/src/core/sml/fixtures/book.fixture.ts";

afterEach(removeCopies);

async function findings(now: string, old?: string): Promise<string[]> {
  const { text } = await runAo(["check", now, ...(old === undefined ? [] : ["--against", old])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const FEES = ["=B2/C2", "=B3/C3", "=B4/C4"];
/** Sheet "Punts": table Fleet of three punts, its last column as `fees` gives it; its style taken out where not `styled`. */
function punts({ fees = FEES, styled = true, fill = false }: { readonly fees?: readonly string[]; readonly styled?: boolean; readonly fill?: boolean } = {}): string {
  const s = new XSheet("Punts");
  s.cols.push({ min: 1, max: 4, width: 14 });
  s.line(1, 1, ["Punt", "Fee", "Outings", "Each"].map((v) => ({ v })));
  for (const [k, name] of ["Quince", "Damson", "Bullace"].entries()) {
    const each = fees[k] ?? "";
    const look = fill ? { s: { fill: "DDE8D0" } } : {};
    s.line(k + 2, 1, [{ v: name, ...look }, { v: 12 + k, ...look }, { v: 4, ...look }, each.startsWith("=") ? { f: each.slice(1), v: (12 + k) / 4, ...look } : { v: each, ...look }]);
  }
  s.tables.push({ name: "Fleet", ref: "A1:D4", totals: false, columns: ["Punt", "Fee", "Outings", "Each"].map((name) => ({ name })) });
  const file = bookFile("Punts.xlsx", [s]);
  const plain = (xml: string): string => xml.replace(/<tableStyleInfo [^>]*>/u, "");
  if (!styled) writeFileSync(file, editedPart(new Uint8Array(readFileSync(file)), "xl/tables/table1.xml", plain));
  return file;
}

it("names a table that lost its style, with how to give it again", async () => {
  expect(await findings(punts({ styled: false }), punts())).toEqual([
    '- table "Fleet" on sheet "Punts": has lost its style, TableStyleMedium2, so Excel shows it without that style\'s colours, stripes and lines. Unless that was asked for, give it that style (openpyxl: ws.tables["Fleet"].tableStyleInfo); LibreOffice drops it as it saves, so do this after its last save.',
  ]);
});

it("says nothing of a table that keeps its style, never had one, or whose rows the change filled", async () => {
  expect(await findings(punts(), punts())).toEqual([]);
  expect(await findings(punts({ styled: false }), punts({ styled: false }))).toEqual([]);
  expect(await findings(punts({ styled: false, fill: true }), punts())).toEqual([]);
});

it("names LibreOffice's words for an error typed where a formula was, and where no old file is known", async () => {
  const now = punts({ fees: ["Err:502", FEES[1] ?? "", "Err:522"] });
  expect(await findings(now, punts())).toEqual([
    '- sheet "Punts", D2 and D4: show Err:502, Err:522, LibreOffice\'s words for an error, typed as text where a value belongs. Write the formulas there, `=B2/C2` in D2 and `=B4/C4` in D4, mended where they give an error.',
  ]);
  expect(await findings(now)).toEqual([expect.stringContaining('sheet "Punts", D2 and D4: show Err:502, Err:522, ')]);
});

it("says nothing of such words that stood there before, or of a list of them", async () => {
  const listed = punts({ fees: ["Err:502", "Err:508", "Err:522"] });
  expect(await findings(listed)).toEqual([]);
  expect(await findings(punts({ fees: ["Err:502", "3", "4"] }), punts({ fees: ["Err:502", "3", "4"] }))).toEqual([]);
});

it("says that the sheet is in the typeface where another sheet of the workbook is in one of its own", async () => {
  const styled = (...sheets: readonly XSheet[]): string => {
    const file = bookFile("Moorings.xlsx", [...sheets]);
    writeFileSync(file, editedPart(new Uint8Array(readFileSync(file)), "xl/styles.xml", (xml) => xml.replaceAll(/<font><b\/><sz val="11"\/>.*?<\/font>/gu, '<font><b/><sz val="11"/></font>')));
    return file;
  };
  const fees = new XSheet("Fees");
  for (const [k, name] of ["Quince", "Damson"].entries()) fees.line(k + 1, 1, [{ v: name, s: { font: { name: "Arial" } } }]);
  const list = new XSheet("List");
  list.line(1, 1, [{ v: "Punt", s: { font: { bold: true } } }]);
  for (const [k, name] of ["Quince", "Damson", "Bullace"].entries()) list.line(k + 2, 1, [{ v: name }]);
  expect(await findings(styled(fees, list))).toEqual([expect.stringContaining('sheet "List", A1: has a font with no typeface named, and LibreOffice shows it in a serif where the rest of the sheet is in Calibri. Set Calibri on it')]);
});

it("asks for the typeface the sheet had before the change where more new cells stand beside the old ones in another", async () => {
  const sheet = (added: boolean): string => {
    const s = new XSheet("Moorings");
    for (const [k, name] of ["Quince", "Damson"].entries()) s.line(k + 1, 1, [{ v: name, s: { font: { name: "Arial" } } }, { v: 12 + k, s: { font: { name: "Arial" } } }]);
    if (added) {
      s.line(5, 1, [{ v: "Punt", s: { font: { bold: true } } }]);
      for (const [k, name] of ["Bullace", "Medlar", "Sloe"].entries()) s.line(k + 6, 1, [{ v: name }, { v: 40 - k }]);
    }
    const file = bookFile("Moorings.xlsx", [s]);
    writeFileSync(file, editedPart(new Uint8Array(readFileSync(file)), "xl/styles.xml", (xml) => xml.replaceAll(/<font><b\/><sz val="11"\/>.*?<\/font>/gu, '<font><b/><sz val="11"/></font>')));
    return file;
  };
  expect(await findings(sheet(true), sheet(false))).toEqual([expect.stringContaining('A5: has a font with no typeface named, and LibreOffice shows it in a serif where the sheet was in Arial before the change. Set Arial on it')]);
});

it("names cells in the serif LibreOffice gives a font of no name, unless they had it before", async () => {
  const styled = (font: string, total: readonly { readonly f: string }[] = []): string => {
    const s = new XSheet("Moorings");
    s.line(1, 1, [{ v: "Punt", s: { font: { bold: true } } }, { v: "Fee", s: { font: { bold: true } } }]);
    for (const [k, name] of ["Quince", "Damson", "Bullace"].entries()) s.line(k + 2, 1, [{ v: name }, { v: 12 + k }]);
    if (total.length > 0) s.line(5, 2, total);
    const file = bookFile("Moorings.xlsx", [s]);
    writeFileSync(file, editedPart(new Uint8Array(readFileSync(file)), "xl/styles.xml", (xml) => xml.replaceAll(/<font><b\/><sz val="11"\/>.*?<\/font>/gu, `<font><b/><sz val="11"/>${font}</font>`)));
    return file;
  };
  const chosen = '<name val="Cambria"/><family val="1"/>';
  const put = '<name val="Cambria"/><family val="0"/><charset val="1"/>';
  expect(await findings(styled(put), styled('<name val="Calibri"/>'))).toEqual([
    '- sheet "Moorings", A1 to B1: show in Cambria, a serif, where the workbook is in Calibri: LibreOffice saves it so where a script set a font and named no typeface. Set Calibri on them and leave the rest of each font as it is (openpyxl: f = copy(cell.font); f.name = "Calibri"; cell.font = f), and name it in each font you set.',
  ]);
  expect(await findings(styled(""), styled('<name val="Calibri"/>'))).toEqual([expect.stringContaining('sheet "Moorings", A1 to B1: have a font with no typeface named, and LibreOffice shows them in a serif where the workbook is in Calibri.')]);
  // Excel shows the workbook's own typeface in those, so they come after all else.
  expect(await findings(styled("", [{ f: "SUM(B2:B4)" }]), styled('<name val="Calibri"/>'))).toEqual([expect.stringContaining("B5"), expect.stringContaining("no typeface named")]);
  expect(await findings(styled(put), styled(put))).toEqual([]);
  expect(await findings(styled(chosen), styled('<name val="Calibri"/>'))).toEqual([]);
});

it("counts the cells it does not name one by one, not the runs they stand in", async () => {
  const s = new XSheet("Moorings");
  const bold = { font: { bold: true } };
  for (const [k, name] of ["Quince", "Damson", "Bullace", "Medlar", "Sloe", "Whitebeam"].entries())
    s.line(2 * k + 1, 1, [{ v: name, s: bold }, { v: "north bank", s: bold }, { v: 12 + k }, { v: 40 - k }, { v: 7 }]);
  const file = bookFile("Moorings.xlsx", [s]);
  const now = written("Moorings.xlsx", editedPart(new Uint8Array(readFileSync(file)), "xl/styles.xml", (xml) => xml.replaceAll(/<font><b\/><sz val="11"\/>.*?<\/font>/gu, "<font><b/></font>")));
  expect(await findings(now, file)).toEqual([expect.stringContaining('sheet "Moorings", A1 to B1, A3 to B3, A5 to B5 and 6 more: have a font with no typeface named')]);
});

it("asks for the size of the cells beside where such a font has no size either", async () => {
  const styled = (font: string): string => {
    const s = new XSheet("Moorings");
    s.line(1, 1, [{ v: "Punt", s: { font: { bold: true } } }, { v: "Fee", s: { font: { bold: true } } }]);
    for (const [k, name] of ["Quince", "Damson", "Bullace"].entries()) s.line(k + 2, 1, [{ v: name, s: { font: { size: 9 } } }, { v: 12 + k, s: { font: { size: 9 } } }]);
    const file = bookFile("Moorings.xlsx", [s]);
    return written("Moorings.xlsx", editedPart(new Uint8Array(readFileSync(file)), "xl/styles.xml", (xml) => xml.replaceAll(/<font><b\/><sz val="11"\/>.*?<\/font>/gu, font)));
  };
  const old = styled('<font><b/><sz val="9"/><name val="Calibri"/></font>');
  expect(await findings(styled("<font><b/></font>"), old)).toEqual([
    expect.stringContaining('Set Calibri on them, and size 9 where a font has none, and leave the rest of each font as it is (openpyxl: f = copy(cell.font); f.name = "Calibri"; f.sz = f.sz or 9; cell.font = f)'),
  ]);
  expect(await findings(styled('<font><b/><sz val="9"/></font>'), old)).toEqual([expect.stringContaining("Set Calibri on them and leave the rest of each font as it is")]);
});

it("says nothing of a font of no name that the old file has too, written with a prefix on every element", async () => {
  const s = new XSheet("Moorings");
  s.line(1, 1, [{ v: "Punt", s: { font: { bold: true } } }, { v: "Fee" }]);
  const nameless = (xml: string): string => xml.replaceAll(/<font><b\/><sz val="11"\/>.*?<\/font>/gu, "<font><b/></font>");
  const prefixed = (xml: string): string => nameless(xml).replaceAll(/<(\/?)([a-zA-Z])/gu, "<$1x:$2").replace("xmlns=", "xmlns:x=");
  const [now, old] = [nameless, prefixed].map((edit) => written("Moorings.xlsx", editedPart(new Uint8Array(readFileSync(bookFile("Moorings.xlsx", [s]))), "xl/styles.xml", edit))) as [string, string];
  expect(await findings(now, old)).toEqual([]);
  expect(await findings(now, bookFile("Moorings.xlsx", [s]))).toEqual([expect.stringContaining('sheet "Moorings", A1: has a font with no typeface named')]);
});

/** Sheet "Punts" with a comment on A1 as Excel stores one people answer, twice; `kept` is what a program left of the two, `by` the name on the note, `who` the person's. */
function answered(kept: "both" | "note" | "none", by = "tc", who?: string): string {
  const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  const THREADS = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";
  const note = {
    contentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml",
    text: `<comments xmlns="${MAIN}"><authors><author>${by}</author></authors><commentList><comment ref="A1" authorId="0"><text><t>[Threaded comment]\n\nYour version of Excel allows you to read this threaded comment.\n\nComment:\n    Is the tar dry on this one?</t></text></comment></commentList></comments>`,
  };
  const thread = {
    contentType: "application/vnd.ms-excel.threadedcomments+xml",
    text: `<ThreadedComments xmlns="${THREADS}"><threadedComment ref="A1" personId="{1}" id="{2}"><text>Is the tar dry on this one?</text></threadedComment></ThreadedComments>`,
  };
  const rels = [
    { id: "rId1", type: "comments", target: "../comments1.xml" },
    { id: "rId2", type: "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment", target: "../threadedComments/threadedComment1.xml" },
  ].slice(0, { both: 2, note: 1, none: 0 }[kept]);
  const persons = { contentType: "application/vnd.ms-excel.person+xml", text: `<personList xmlns="${THREADS}"><person displayName="${who ?? ""}" id="{1}"/></personList>` };
  const people = who === undefined ? {} : { "xl/persons/person.xml": persons };
  const bookRels = who === undefined ? [] : [{ id: "rId90", type: "http://schemas.microsoft.com/office/2017/10/relationships/person", target: "persons/person.xml" }];
  const parts = { ...people, ...(kept === "none" ? {} : { "xl/comments1.xml": note }), ...(kept === "both" ? { "xl/threadedComments/threadedComment1.xml": thread } : {}) };
  const body = '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Quince</t></is></c></row></sheetData>';
  return written("Punts.xlsx", bookBytes({ sheets: [{ name: "Punts", body, rels }], parts, bookRels }));
}

it("says of a comment kept as Excel's note for older programs that nobody can reply to it, and only of one that left no note that it is gone", async () => {
  expect(await findings(answered("note"), answered("both"))).toEqual([
    '- sheet "Punts": the comment "Is the tar dry on this one?" at A1 is a plain note now, with Excel\'s words on threaded comments before its own, and nobody can reply to it.',
  ]);
  expect(await findings(answered("none"), answered("both"))).toEqual([expect.stringContaining('the comment "Is the tar dry on this one?" at A1 is gone')]);
});

it("asks for the person's name on such a note that LibreOffice signed for nobody, and takes it for no new one", async () => {
  const old = answered("both", "tc", "Wenna Hocking");
  expect(await findings(answered("note", "Unknown Author", "Wenna Hocking"), old)).toEqual([
    expect.stringContaining('the comment "Is the tar dry on this one?" at A1 is a plain note now'),
    expect.stringMatching(/^- sheet "Punts", A1: a note that Wenna Hocking wrote no longer says so: it is signed "Unknown Author" now\. Put the name back \(openpyxl: cell\.comment\.author = "Wenna Hocking"/u),
  ]);
  expect(await findings(answered("note", "Unknown Author"), answered("both"))).toEqual([expect.stringContaining("is a plain note now")]);
});

it("says nothing of widths that are the sheet's own default, or are its default now, or of columns hidden, or of a drop-down list on no cell, once a program leaves them out", async () => {
  const X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
  const sheet = (cols: string, list: string): string =>
    written("Punts.xlsx", bookBytes({ sheets: [{ name: "Punts", body: `${cols}<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Quince</t></is></c></row></sheetData>${list}` }] }));
  const wide = '<col min="1" max="1" width="27.3" customWidth="1"/>';
  const listOn = (at: string): string =>
    `<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="${X14}"><x14:dataValidations count="1" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:dataValidation type="list" allowBlank="1"><x14:formula1><xm:f>List!A1:A3</xm:f></x14:formula1><xm:sqref>${at}</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>`;
  const left = sheet(`<cols>${wide}</cols>`, "");
  expect(await findings(left, sheet(`<cols>${wide}<col min="2" max="250" width="9.140625"/><col min="251" max="254" width="0" hidden="1" customWidth="1"/></cols>`, listOn("#REF!")))).toEqual([]);
  expect(await findings(left, sheet(`<cols>${wide}<col min="2" max="4" width="14.7" customWidth="1"/></cols>`, listOn("B2:B9")))).toEqual([
    '- sheet "Punts": the drop-down list on B2:B9 and the column widths are gone.',
  ]);
  const asDefault = sheet(`<sheetFormatPr defaultColWidth="14.7109375" defaultRowHeight="15"/><cols>${wide}</cols>`, "");
  expect(await findings(asDefault, sheet(`<cols>${wide}<col min="2" max="16384" width="14.7"/></cols>`, ""))).toEqual([]);
});

/** Sheet "Fares": a route's fare looked up by a function that LibreOffice 24.2 does not know, twice that, and a fare in words of a form of its own. */
function fares({ saved = false, by = '_xlfn.XLOOKUP("Slip",A2:A4,B2:B4)' }: { readonly saved?: boolean; readonly by?: string } = {}): string {
  const s = new XSheet("Fares");
  s.cols.push({ min: 1, max: 4, width: 14 });
  s.line(1, 1, ["Route", "Fare", "What", "Comes to"].map((v) => ({ v })));
  s.line(2, 1, [{ v: "Slip" }, { v: 40 }, { v: "Slip" }, { f: by, v: 40 }]);
  s.line(3, 1, [{ v: "Quay" }, { v: 55 }, { v: "Both ways" }, { f: "D2*2", v: 80 }]);
  s.line(4, 1, [{ v: "Weir" }, { v: 70 }, { v: "In words" }, { f: 'TEXT(B4,"[$-809]0.0")', v: "70.0" }]);
  const file = bookFile("Fares.xlsx", [s]);
  const wrong = (xml: string, at: string, error: string): string => xml.replace(new RegExp(`<c r="${at}"([^>]*?)(?: t="str")?>(<f>.*?</f>)<v>[^<]*</v></c>`, "u"), `<c r="${at}"$1 t="e">$2<v>${error}</v></c>`);
  const anew = (xml: string): string => wrong(wrong(wrong(xml, "D2", "#NAME?"), "D3", "#NAME?"), "D4", "#VALUE!").replace(/(?<=_xlfn\.)[A-Z]+/gu, (name) => name.toLowerCase());
  if (saved) writeFileSync(file, editedPart(new Uint8Array(readFileSync(file)), "xl/worksheets/sheet1.xml", anew));
  return file;
}

it("knows an error that the program which saved the file left where it could not work a formula out, and stores what it comes to", async () => {
  const now = fares({ saved: true });
  const line =
    '- Fares!D2, Fares!D3 and Fares!D4: Fares!D2 shows "#NAME?" and comes to "40", as the program that saved the file could not work it out; 2 more as well. The formulas are right: run ao check on the file with --values after its last save by LibreOffice, and it stores their values.';
  expect(await findings(now, fares())).toEqual([line]);
  const { text } = await runAo(["check", now, "--against", fares(), "--values"], { PATH: "" });
  expect(text).toContain("Stored the values of 3 formulas");
  expect(text).toContain("nothing to mend found");
  let sheet = "";
  editedPart(new Uint8Array(readFileSync(now)), "xl/worksheets/sheet1.xml", (xml) => (sheet = xml));
  expect(sheet).toMatch(/<f>_xlfn\.XLOOKUP\([^<]*<\/f><v>40<\/v>/u);
  expect(sheet).toMatch(/<f>D2\*2<\/f><v>80<\/v>/u);
});

it("names the function that the program did not know, where ao does not work the formula out either", async () => {
  const by = "_xlfn.STOCKHISTORY(A2,45000)";
  expect((await findings(fares({ saved: true, by }), fares())).join("\n")).toContain(
    '- sheet "Fares", D2, D3: show #NAME? in place of a value, as the program that saved the file does not know STOCKHISTORY. Write `=_xlfn.STOCKHISTORY(A2,45000)` in D2 again after its last save by LibreOffice, or a formula with functions that LibreOffice knows.',
  );
});

it("names what brings an error into the formulas that read it, where a figure was typed over with a word", async () => {
  const old = new XSheet("Tolls");
  const now = new XSheet("Tolls");
  for (const [s, toll] of [[old, 12], [now, "to ask"]] as const) {
    s.cols.push({ min: 1, max: 3, width: 14 });
    s.line(1, 1, ["Bridge", "Toll", "Both ways"].map((v) => ({ v })));
    s.line(2, 1, [{ v: "Upper" }, { v: toll }, { f: "B2*2", v: 24 }]);
    s.line(3, 1, [{ v: "Lower" }, { v: 15 }, { f: "C2+B3*2", v: 54 }]);
  }
  const file = bookFile("Tolls.xlsx", [now]);
  writeFileSync(file, editedPart(new Uint8Array(readFileSync(file)), "xl/worksheets/sheet1.xml", (xml) => xml.replace(/<c r="(C[23])"([^>]*)>(<f>.*?<\/f>)<v>[^<]*<\/v>/gu, '<c r="$1"$2 t="e">$3<v>#VALUE!</v>')));
  expect(await findings(file, bookFile("Tolls.xlsx", [old]))).toEqual([
    '- sheet "Tolls", C2, C3: show #VALUE! in place of a value, as Tolls!B2 holds "to ask", which is no number. Write a number in Tolls!B2, or mend the formula of C2, `=B2*2`.',
  ]);
});

it("names the cell that a new formula has its error from, where that one showed it before the change", async () => {
  const sheet = (total: boolean): XSheet => {
    const s = new XSheet("Loads");
    s.cols.push({ min: 1, max: 3, width: 14 });
    s.line(1, 1, ["Mill", "Sacks", "Weight"].map((v) => ({ v })));
    [12, 9, 15].forEach((n, k) => s.line(k + 2, 1, [{ v: `Mill ${k + 1}` }, { v: n }, { f: `B${k + 2}*25`, v: n * 25 }]));
    s.line(6, 1, [{ v: "All" }, { v: "" }, { f: "SUM(C2:C4)", v: 900 }]);
    if (total) s.line(7, 1, [{ v: "In tonnes" }, { v: "" }, { f: "C6/1000", v: 0.9 }]);
    return s;
  };
  const file = (total: boolean): string => {
    const f = bookFile("Loads.xlsx", [sheet(total)]);
    const na = (xml: string): string => xml.replace(/<c r="(C[3-7])"([^>]*)>(<f>.*?<\/f>)<v>[^<]*<\/v>/gu, (whole: string, at: string, look: string, formula: string) => (at === "C4" ? whole : `<c r="${at}"${look} t="e">${at === "C3" ? "<f>VLOOKUP(A3,A20:B22,2,FALSE)</f>" : formula}<v>#N/A</v>`));
    writeFileSync(f, editedPart(new Uint8Array(readFileSync(f)), "xl/worksheets/sheet1.xml", na));
    return f;
  };
  expect(await findings(file(true), file(false))).toEqual([
    '- sheet "Loads", C7: shows #N/A in place of a value, as Loads!C3 does, which it reads. Mend the formula of Loads!C3, `=VLOOKUP(A3,A20:B22,2,FALSE)`, or say in your reply that it stood so before.',
  ]);
});
