// The side-by-side job whole: a two-page guide with a title, headings, paragraphs, bullets, a three-column table of
// data and a closing table becomes a two-language document in one save, with no refusal. Its own lines go into
// tables that lay them out, the other language beside each: no lines, no header row. The tables of data stay tables of
// data, widened by columns in the other language: their grid, header row and header fill stay. No two tables touch.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const p = (t: string, style?: string): string =>
  `<w:p>${style === undefined ? "" : `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>`}<w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;
const td = (t: string, w: number, fill?: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/>${fill === undefined ? "" : `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`}</w:tcPr>${p(t)}</w:tc>`;
const dataTable = (rows: readonly (readonly string[])[]): string => {
  const w = Math.floor(9000 / (rows[0]?.length ?? 1));
  const grid = (rows[0] ?? []).map(() => `<w:gridCol w:w="${w}"/>`).join("");
  const body = rows
    .map((r, k) =>
      k === 0
        ? `<w:tr><w:trPr><w:tblHeader/></w:trPr>${r.map((t) => td(t, w, "DCE6F2")).join("")}</w:tr>`
        : `<w:tr>${r.map((t) => td(t, w)).join("")}</w:tr>`,
    )
    .join("");
  return `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid>${grid}</w:tblGrid>${body}</w:tbl>`;
};

/** A paragraph of about ninety made-up words, the k-th of the guide. */
const long = (k: number): string =>
  Array.from(
    { length: 9 },
    (_, i) =>
      `Volunteers mend lamps, kettles and coats at bench ${k * 9 + i + 1} while visitors watch and learn.`,
  ).join(" ");

const DATES = [
  ["Date", "Place", "Hours"],
  ["3 April", "Old school", "10 to 1"],
  ["8 May", "Chapel hall", "2 to 5"],
];
const CONTACTS = [
  ["Role", "Name"],
  ["Host", "Oda Brenner"],
];
const OTHER: Readonly<Record<string, string>> = {
  "Repair café guide": "Guía del café de reparación",
  "Why repair": "Por qué reparar",
  "What to bring": "Qué traer",
  "A broken thing": "Un objeto roto",
  "Its cable or charger": "Su cable o cargador",
  Patience: "Paciencia",
  "Session dates": "Fechas de las sesiones",
  Contacts: "Contactos",
  "Write to the host before you come.": "Escriba a la anfitriona antes de venir.",
  Date: "Fecha",
  Place: "Lugar",
  Hours: "Horario",
  "3 April": "3 de abril",
  "Old school": "Escuela vieja",
  "10 to 1": "de 10 a 13",
  "8 May": "8 de mayo",
  "Chapel hall": "Sala de la capilla",
  "2 to 5": "de 14 a 17",
  Role: "Función",
  Name: "Nombre",
  Host: "Anfitriona",
  "Oda Brenner": "Oda Brenner",
};
const other = (t: string): string => OTHER[t] ?? `(es) ${t.slice(0, 40)}`;

const GUIDE = (): string =>
  wordFile(
    "Repair cafe guide.docx",
    [
      p("Repair café guide", "Title"),
      p("Why repair", "Heading1"),
      p(long(0)),
      p(long(1)),
      p(long(2)),
      p("What to bring", "Heading1"),
      p("A broken thing", "ListBullet"),
      p("Its cable or charger", "ListBullet"),
      p("Patience", "ListBullet"),
      p(long(3)),
      p(long(4)),
      p("Session dates", "Heading1"),
      dataTable(DATES),
      p("Contacts", "Heading1"),
      p("Write to the host before you come."),
      dataTable(CONTACTS),
      p("Thanks for coming."),
    ].join(""),
  );

/**
 * The agent's one save: each of its own lines a row behind its anchor, its words left and the other language right;
 * each table of data widened by a column in the other language for each of its own; an empty line after the dates.
 */
function twoLanguages(lines: string[]): string[] {
  // A long line goes on in {anchor}+ lines: joined first, as the row line holds the whole paragraph.
  const ls = lines.reduce<string[]>((acc, l) => {
    const more = /^\{[0-9a-z]{6}\}\+ (.*)$/u.exec(l);
    if (more === null) acc.push(l);
    else acc[acc.length - 1] = `${acc.at(-1) ?? ""} ${more[1] ?? ""}`;
    return acc;
  }, []);
  // A cell's fill stays before its words, the new cell's too.
  const beside = (cell: string): string => {
    const [, fill = "", words = ""] = /^(\[[^\]]*\] )?(.*)$/u.exec(cell) ?? [];
    return `${fill}${other(words)}`;
  };
  const out: string[] = [];
  let table = false;
  for (const l of ls) {
    const m = /^(\{[0-9a-z]{6}\}) (.*)$/u.exec(l);
    const content = m?.[2] ?? "";
    if (m === null || content.includes("⟦") || content === "Thanks for coming.") {
      if (table && !content.startsWith("|")) out.push("");
      table = content.includes("⟦table");
      out.push(l);
      continue;
    }
    if (content.startsWith("| ")) {
      const cells = content.slice(2, -2).split(" | ");
      out.push(`${m[1] ?? ""} | ${[...cells, ...cells.map(beside)].join(" | ")} |`);
      continue;
    }
    if (table) out.push("");
    table = false;
    const words = content.replace(/^(?:\[[^\]]*\] |# |- ⟨[^⟩]*⟩ )/u, "");
    out.push(
      `${m[1] ?? ""} | ${content} | ${content.slice(0, content.length - words.length)}${other(words)} |`,
    );
  }
  return out;
}

/** The body's tables and paragraphs in order, a table with its properties, first row's properties and rows. */
function body(file: string): { kind: "T" | "P"; xml: string }[] {
  const xml = /<w:body>([\s\S]*)<\/w:body>/u.exec(mainXml(file))?.[1] ?? "";
  return [...xml.matchAll(/<w:tbl>[\s\S]*?<\/w:tbl>|<w:p(?:\/>|[ >][\s\S]*?<\/w:p>)/gu)].map(
    (m) => ({
      kind: m[0].startsWith("<w:tbl>") ? "T" : "P",
      xml: m[0],
    }),
  );
}
const rowsOf = (t: string): string[][] =>
  [...t.matchAll(/<w:tr\b[\s\S]*?<\/w:tr>/gu)].map((tr) =>
    [...tr[0].matchAll(/<w:tc>[\s\S]*?<\/w:tc>/gu)].map((tc) =>
      [...tc[0].matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((x) => x[1]).join(""),
    ),
  );
/** A table's first row, less the old properties a tracked change of its cells records. */
const firstRow = (t: string): string =>
  (/<w:tr\b[\s\S]*?<\/w:tr>/u.exec(t)?.[0] ?? "").replace(
    /<w:tcPrChange\b[\s\S]*?<\/w:tcPrChange>/gu,
    "",
  );

describe("a guide made a two-language side-by-side document", () => {
  for (const track of [false, true])
    it(`in one save with no refusal: its lines laid out beside the other language, its tables of data widened${track ? ", tracked" : ""}`, async () => {
      const file = GUIDE();
      await runAo(["open", file, ...(track ? ["--track"] : [])], {});
      editBody(file, twoLanguages);
      const saved = await runAo(["save", file], {});
      expect(saved.text).not.toMatch(/Not saved|Not written|could not/u);
      expect(saved.exit).toBe(0);
      const blocks = body(file);
      // No two tables touch: Word would join them.
      const kinds = blocks.map((b) => b.kind).join("");
      expect(kinds).not.toContain("TT");
      const tables = blocks.flatMap((b) => (b.kind === "T" ? [b.xml] : []));
      expect(tables).toHaveLength(4);
      const [lead, dates, contacts, close] = tables as [string, string, string, string];
      // The tables that lay out the guide's own lines: no lines, no header row, no shade.
      for (const t of [lead, contacts]) {
        expect(t).toContain('<w:tblStyle w:val="TableNormal"/>');
        expect(t).not.toMatch(/<w:tblBorders>|<w:tcBorders>|<w:tblHeader\/>|<w:shd /u);
        expect(rowsOf(t).every((r) => r.length === 2)).toBe(true);
      }
      expect(lead).toMatch(/<w:pStyle w:val="Title"\/>[\s\S]*Repair café guide/u);
      expect(lead).toMatch(/<w:pStyle w:val="Heading1"\/>[\s\S]*Why repair/u);
      expect(lead).toMatch(/<w:numPr>[\s\S]*A broken thing/u);
      // The tables of data stay tables of data, widened by the other language's columns.
      expect(rowsOf(dates)).toEqual(DATES.map((r) => [...r, ...r.map(other)]));
      expect(rowsOf(close)).toEqual(CONTACTS.map((r) => [...r, ...r.map(other)]));
      for (const t of [dates, close]) {
        expect(t).toContain('<w:tblStyle w:val="TableGrid"/>');
        expect(firstRow(t)).toContain("<w:tblHeader/>");
        expect((firstRow(t).match(/w:fill="DCE6F2"/gu) ?? []).length).toBe(rowsOf(t)[0]?.length);
      }
      if (track) expect((dates.match(/<w:cellIns /gu) ?? []).length).toBe(9);
    });
});
