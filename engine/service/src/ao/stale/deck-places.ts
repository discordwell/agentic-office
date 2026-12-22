// The places of a deck's words, read from its folder's files: each slide's title under its number, its lines, its
// tables' rows, what its charts draw, its notes and its pictures' alt text, and what deck.md gives every slide.
import { matchText } from "@agentic-office/contracts/marks";
import { allPieces, type PieceNode, type SlideDoc } from "../deck/tree.ts";
import { raised, type Place, type PlaceKind } from "./places.ts";

/** A slide's file, read. */
export interface SlideFile {
  readonly file: string;
  readonly doc: SlideDoc;
}

const plain = (text: string): string => matchText(raised(text)).trim();
/** The placeholder a piece is, by the first word of its line: "title", "footer". */
const nameOf = (p: PieceNode): string => p.label.split(" · ")[0]?.trim() ?? "";
const isTitle = (p: PieceNode): boolean => /^(?:center(?:ed)? )?title(?! \d)/iu.test(nameOf(p));
const RUNNING = /^(?:footer|date|header)/iu;
/** What deck.md gives of the whole deck: its title, and the words at every slide's foot. */
const WHOLE: readonly (readonly [RegExp, PlaceKind])[] = [
  [/^title: (.+)$/u, "unseen"],
  [/^footer: (.+)$/u, "running"],
];

/** What a label's field for the series, the point or the value holds in the file, "[SERIES NAME]": a viewer shows the name. */
const FIELD = /\[\p{Lu}[\p{Lu} ]*\]/gu;

function chartPlaces(p: PieceNode, id: string, at: (line: number) => string): Place[] {
  const { chart } = p;
  if (chart === null) return [];
  const words = [
    ...(chart.title === null ? [] : [{ what: "title", ...chart.title }]),
    ...chart.axes.map((a) => ({ what: `axis ${a.axis}`, text: a.text, line: a.line })),
    ...chart.labels.map((l) => ({ what: `label ${l.series} ${l.point}`, text: l.text.replace(FIELD, ""), line: l.line })),
  ];
  const drawn = chart.categories?.cut === false ? chart.categories.list.map(plain) : [];
  return [
    ...words.flatMap((w): Place[] =>
      w.text === "" ? [] : [{ id: `${id} ${w.what}`, at: at(w.line), text: plain(w.text), kind: w.what === "title" ? "head" : "line" }],
    ),
    ...chart.series.flatMap((s, k): Place[] => {
      const cells = [plain(s.name), ...s.values];
      const place = { id: `${id} series ${k}`, at: at(s.line), text: cells.join(" | "), kind: "row" as const, cells };
      return s.cut || drawn.length === 0 ? [] : [{ ...place, table: id, drawn, computed: true }];
    }),
  ];
}

function piecePlaces(p: PieceNode, first: boolean, at: (line: number) => string): Place[] {
  const id = p.anchor ?? `new ${at(p.line)}`;
  const kind: PlaceKind = RUNNING.test(nameOf(p)) ? "running" : first && /^subtitle/iu.test(nameOf(p)) ? "head" : "line";
  if (/^slide number/iu.test(nameOf(p))) return [];
  const head = p.rows[0]?.cells.map((c) => plain(c.text)).join(" | ") ?? "";
  return [
    ...(p.text === null || p.text === "" ? [] : [{ id, at: at(p.line), text: plain(p.text), kind }]),
    ...p.paras.map((x) => ({ id: x.anchor ?? `${id} ${x.line}`, at: at(x.line), text: plain(x.text), kind, item: x.level, list: id })),
    ...p.rows.map((r, k): Place => {
      const cells = r.cells.map((c) => plain(c.text));
      return { id: r.cells[0]?.anchor ?? `${id} row ${k}`, at: at(r.line), text: cells.join(" | "), kind: "row", cells, table: id, under: head };
    }),
    ...p.items.flatMap((x, k) =>
      x.fields.filter((f) => f.key === "text").map((f, n) => ({ id: `${id} item ${k} ${n}`, at: at(f.line), text: plain(f.value), kind })),
    ),
    ...chartPlaces(p, id, at),
    ...[p.alt, p.altTitle].flatMap((a, k): Place[] =>
      a === null || a.text === "" ? [] : [{ id: `${id} alt ${k}`, at: `${p.chart === null ? "an alt text" : "a chart's alt text"} (${at(a.line)})`, text: plain(a.text), kind: "unseen" }],
    ),
  ];
}

/** The places of the deck, its slides in their order. */
export function deckPlaces(slides: readonly SlideFile[], deckMd: string): Place[] {
  const whole = deckMd.split("\n").flatMap((line, k) =>
    WHOLE.flatMap(([is, kind]): Place[] => {
      const text = is.exec(line)?.[1]?.trim() ?? "";
      return text === "" ? [] : [{ id: `deck ${String(is)}`, at: `deck.md line ${k + 1}`, text, kind }];
    }),
  );
  const foot = whole.find((p) => p.kind === "running")?.text;
  return [
    ...whole,
    ...slides.flatMap(({ file, doc }, k): Place[] => {
      const at = (line: number): string => `${file} line ${line}`;
      const pieces = allPieces(doc.pieces);
      const title = pieces.find(isTitle);
      const said = plain(title?.text ?? title?.paras.map((x) => x.text).join(" ") ?? "");
      const own = pieces.filter((p) => p !== title).flatMap((p) => piecePlaces(p, k === 0, at));
      return [
        // The slide itself, by its title: what "see slide 4" and a line of an agenda name.
        { id: `slide ${doc.head?.anchor ?? file}`, at: at(title?.line ?? 1), text: said, kind: "head", level: k === 0 ? 0 : 1, slide: k + 1 },
        // A footer deck.md gives every slide is put right there.
        ...own.filter((p) => p.kind !== "running" || p.text !== foot),
        ...(doc.notes?.paras ?? []).map((x): Place => ({ id: x.anchor ?? `${file} notes ${x.line}`, at: at(x.line), text: plain(x.text), kind: "aside", under: said })),
      ];
    }),
  ];
}
