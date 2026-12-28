// check, of a PDF: its notes, empty fields, layers, files inside it and earlier states of itself, by page, as data.
import { expect, test } from "vitest";
import { check, type Held } from "../index.ts";
import { latin1 } from "../pdf/testing/calls.ts";
import { pdf } from "../pdf/testing/pdf.ts";

async function held(file: Uint8Array): Promise<readonly Held[]> {
  const r = await check(file);
  if (!r.ok) throw new Error(r.refused[0]?.said);
  expect(r.format).toBe("pdf");
  return r.holds;
}
const of = async <K extends Held["kind"]>(file: Uint8Array, kind: K): Promise<Extract<Held, { kind: K }>[]> => (await held(file)).filter((h): h is Extract<Held, { kind: K }> => h.kind === kind);

test("a note is told once with its answers, and a link or a form's box is no note", async () => {
  const file = pdf([
    { text: [{ at: [72, 72], words: "Rules" }] },
    {
      on: [
        { box: [72, 72, 20, 20], keys: "/Subtype /Text /T (Karl Wren) /Contents (From May?) /M (D:20270301090000Z)" },
        { box: [72, 72, 20, 20], keys: "/Subtype /Text /T (Ann Lark) /Contents (From June.) /IRT {m0}" },
        { box: [72, 72, 20, 20], keys: "/Subtype /Text /T (Ann Lark) /State (Completed) /StateModel (Review) /IRT {m0}" },
        { box: [72, 172, 60, 20], keys: "/Subtype /Link /A << /S /URI /URI (https://heron.example) >>" },
      ],
    },
  ]);
  expect(await of(file, "comment")).toMatchObject([{ author: "Karl Wren", text: "From May?", settled: true, answers: [{ author: "Ann Lark", text: "From June." }], pages: [2], lines: [] }]);
});

test("a field that holds nothing is a place to fill in, one with words is none", async () => {
  const field = (name: string, value: string): string => `/Subtype /Widget /FT /Tx /T (${name}) /V (${value})`;
  const file = pdf([{ on: [{ box: [72, 72, 200, 20], keys: field("Client", "") }, { box: [72, 102, 200, 20], keys: field("Boat", "Gig 4") }] }]);
  expect(await of(file, "open_place")).toMatchObject([{ name: "Client", place: "field", pages: [1] }]);
});

test("layers that do not show, files inside it, links to a disk and scripts are told", async () => {
  const file = pdf([{ on: [{ box: [72, 72, 60, 20], keys: "/Subtype /Link /A << /S /Launch /F (C:\\\\data\\\\fees.xlsx) >>" }] }], {
    catalog: "/OCProperties << /OCGs [{o0} {o1}] /D << /OFF [{o1}] >> >> /Names << /EmbeddedFiles << /Names [(a) {o2}] >> /JavaScript << /Names [(b) {o3}] >> >>",
    objects: ["<< /Type /OCG /Name (Plan) >>", "<< /Type /OCG /Name (Draft) >>", "<< /Type /Filespec /F (wages.xlsx) /UF (wages.xlsx) /EF << >> >>", "<< /S /JavaScript /JS (app.alert\\(1\\)) >>"],
  });
  expect((await held(file)).filter((h) => h.kind !== "name" && h.kind !== "property").map((h) => [h.kind, "text" in h ? h.text : "path" in h ? h.path : "file" in h ? h.file : ""])).toEqual([["hidden", "Draft"], ["path", "C:\\data\\fees.xlsx"], ["embedded", "wages.xlsx"], ["macros", ""]]);
});

test("who made it and its title are told, and earlier states that a program left in it", async () => {
  const file = pdf([{ text: [{ at: [72, 72], words: "Rules" }] }]);
  expect(await held(file)).toMatchObject([{ kind: "name", name: "Ann Teal", as: "author" }, { kind: "property", name: "title", value: "Mooring" }]);
  // Another program sets a new author at the end of the file, and what stood there before stays in it.
  const old = latin1(file);
  const [start] = /\d+(?=\s+%%EOF)/u.exec(old) ?? [];
  const more = `5 0 obj\n<< /Title (Mooring) >>\nendobj\n`;
  const next = `${old}${more}xref\n5 1\n${String(old.length).padStart(10, "0")} 00000 n\r\ntrailer\n<< /Size 8 /Root 1 0 R /Info 5 0 R /Prev ${start} >>\nstartxref\n${old.length + more.length}\n%%EOF\n`;
  expect(await held(Uint8Array.from(next, (c) => c.charCodeAt(0)))).toMatchObject([{ kind: "property", name: "title" }, { kind: "left_in_file", in: "earlier states of the file", count: 1 }]);
});
