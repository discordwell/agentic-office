// Planted drift: a briefing of 12 or more slides with one departure on each of five or six slides: a title in another
// face and size, a bullet in another size, a title in a hex next to its theme slot, a bullet in a face outside the
// theme, a body off its layout's place, and a title typed into a text box over an empty title placeholder. "sections"
// keeps two Section Header slides, whose larger title is the layout's own look and no departure; "habit" sets every
// content title to 40 pt by hand and leaves one at the master's 36 pt.
import { draw } from "../../xlsx/random.ts";
import type { DepartureKind, Diff, Planted } from "../fixture.ts";
import { inch, type GBox, type GDeck, type GPiece } from "../model.ts";
import { layoutBox, TITLE_BOX } from "../masters.ts";
import { briefing } from "./briefing.ts";
import { addPieces, pieceOn, slidesWith, styleRuns, withPiece } from "./edit.ts";
import { para } from "./words.ts";

const CONTENT = ["Title and Content", "Two Content"];
const fmt = (n: number): string => (n / 914_400).toFixed(2);
export const boxText = (b: GBox): string =>
  `x ${fmt(b.x)} y ${fmt(b.y)} w ${fmt(b.w)} h ${fmt(b.h)}`;

/** A hex one step from the slot's own, so it reads as the same colour and does not follow a theme change. */
const nearHex = (hex: string): string =>
  (parseInt(hex, 16) ^ 1).toString(16).toUpperCase().padStart(6, "0");

export function drift(o: {
  readonly seed: number;
  readonly slides?: number;
  readonly variant?: "plain" | "sections" | "habit";
}): { readonly deck: GDeck; readonly planted: readonly Planted[] } {
  const variant = o.variant ?? "plain";
  const size = Math.max(variant === "sections" ? 14 : 12, o.slides ?? 12);
  let deck = briefing({ seed: o.seed, slides: size, sectionHeaders: variant === "sections" });
  const d = draw(o.seed ^ 0x5eed);
  const theme = deck.theme;
  const titled = slidesWith(deck, [...CONTENT, "Title Only"], "Title 1");
  const bodies = d.shuffle(slidesWith(deck, CONTENT, "Content Placeholder 2"));
  const titles = d.shuffle(titled.filter((i) => !bodies.slice(0, 3).includes(i)));
  const [a, c, f] = titles;
  const [b, e, g] = bodies;
  if (a === undefined || b === undefined || c === undefined || e === undefined || g === undefined)
    throw new Error("a drift deck needs five content slides");
  const planted: Planted[] = [];
  const plant = (
    slide: number,
    piece: string,
    paragraph: number | null,
    departure: DepartureKind,
    diffs: Diff[],
    emptyTitle?: string,
  ): void => {
    planted.push({
      kind: "departure",
      departure,
      slide: slide + 1,
      piece,
      paragraph,
      diffs,
      ...(emptyTitle === undefined ? {} : { emptyTitle }),
    });
  };
  if (variant === "habit") {
    for (const i of titled)
      if (i !== a) deck = withPiece(deck, i, "Title 1", (p) => styleRuns(p, { size: 40 }));
    plant(a, "Title 1", 0, "look_differs", [{ prop: "sizePt", value: "36", classValue: "40" }]);
  } else {
    const face = theme.major === "Arial" ? "Times New Roman" : "Arial";
    deck = withPiece(deck, a, "Title 1", (p) => styleRuns(p, { font: face, size: 40 }));
    plant(a, "Title 1", 0, "look_differs", [
      { prop: "face", value: face, classValue: theme.major },
      { prop: "sizePt", value: "40", classValue: "36" },
    ]);
  }
  deck = withPiece(deck, b, "Content Placeholder 2", (p) => styleRuns(p, { size: 20 }, 0));
  plant(b, "Content Placeholder 2", 0, "look_differs", [
    { prop: "sizePt", value: "20", classValue: "24" },
  ]);
  const hex = nearHex(theme.colors["dk2"] ?? "000000");
  deck = withPiece(deck, c, "Title 1", (p) => styleRuns(p, { color: { rgb: hex } }));
  plant(c, "Title 1", 0, "off_theme_color", [{ prop: "color", value: hex, classValue: "tx2" }]);
  const last =
    (pieceOn(deck, g, "Content Placeholder 2") as Extract<GPiece, { kind: "shape" }>).body?.paras
      .length ?? 1;
  deck = withPiece(deck, g, "Content Placeholder 2", (p) =>
    styleRuns(p, { font: "Verdana" }, last - 1),
  );
  plant(g, "Content Placeholder 2", last - 1, "font_not_in_theme", [
    { prop: "face", value: "Verdana", classValue: theme.minor },
  ]);
  const layout = deck.slides[e]?.layout ?? "Title and Content";
  const place = layoutBox(layout, { type: "obj", idx: 1 });
  const moved = { ...place, y: place.y + inch(0.6), h: place.h - inch(0.6) };
  deck = withPiece(deck, e, "Content Placeholder 2", (p) =>
    p.kind === "shape" ? { ...p, box: moved } : p,
  );
  plant(e, "Content Placeholder 2", null, "place_differs", [
    { prop: "place", value: boxText(moved), classValue: boxText(place) },
  ]);
  if (f !== undefined) {
    const old = pieceOn(deck, f, "Title 1");
    const text =
      old?.kind === "shape" ? (old.body?.paras[0]?.runs.map((r) => r.text).join("") ?? "") : "";
    deck = withPiece(deck, f, "Title 1", (p) =>
      p.kind === "shape" ? { ...p, body: { paras: [] } } : p,
    );
    deck = addPieces(deck, f, [
      {
        kind: "shape",
        name: "TextBox 9",
        textBox: true,
        box: TITLE_BOX,
        body: { paras: [para(text, 1, { size: variant === "habit" ? 40 : 36 })] },
      },
    ]);
    plant(f, "TextBox 9", null, "title_in_text_box", [], "Title 1");
  }
  return { deck, planted: planted.sort((x, y) => x.slide - y.slide) };
}
