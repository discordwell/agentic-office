// Charts, links and sections: two charts, each with its embedded workbook, a bullet linked to an outside page, a
// bullet that jumps to the last slide, a hidden slide, three sections that cover every slide, a custom show of
// three slides, and a Section Header slide whose colour map swaps text and background.
import { draw } from "../../xlsx/random.ts";
import { box, type GDeck, type GLink, type GPiece, type GSlide } from "../model.ts";
import { briefing, content, title } from "./briefing.ts";
import { withPiece } from "./edit.ts";
import { para } from "./words.ts";

function linked(p: GPiece, at: number, link: GLink): GPiece {
  if (p.kind !== "shape" || p.body === undefined) return p;
  const paras = p.body.paras.map((q, i) =>
    i === at ? { ...q, runs: q.runs.map((r) => ({ ...r, link })) } : q,
  );
  return { ...p, body: { ...p.body, paras } };
}

export function structure(o: { readonly seed: number }): { readonly deck: GDeck } {
  const d = draw(o.seed ^ 0x5c);
  const base = briefing({ seed: o.seed, slides: 8 });
  const years = ["FY24", "FY25", "FY26", "FY27"];
  const charts = [
    ...base.charts,
    {
      title: "Households served",
      categories: years,
      series: [{ name: "Households", values: years.map(() => d.int(400, 900) * 10) }],
    },
  ];
  const chartSlide: GSlide = {
    layout: "Two Content",
    pieces: [
      title("Households served"),
      content("Content Placeholder 2", 1, [
        para("Growth in the east basin"),
        para("Two new subdivisions"),
      ]),
      {
        kind: "chart",
        name: "Chart 3",
        ph: { type: "obj", idx: 2 },
        box: box(6.75, 2.0, 5.67, 4.76),
        chart: charts.length - 1,
        alt: "Households served by year",
      },
    ],
    notes: ["Counts from the billing system."],
  };
  const hidden: GSlide = {
    layout: "Title and Content",
    hidden: true,
    pieces: [
      title("Options we set aside"),
      content("Content Placeholder 2", 1, [
        para("A flat fee per parcel"),
        para("A levy on assessed value"),
      ]),
    ],
    notes: ["Kept for questions only."],
  };
  const slides = base.slides.map((s) =>
    s.layout === "Section Header" ? { ...s, darkColorMap: true } : s,
  );
  slides.splice(4, 0, chartSlide);
  slides.splice(slides.length - 1, 0, hidden);
  const last = slides.length - 1;
  let deck: GDeck = { ...base, slides, charts };
  deck = withPiece(deck, 1, "Content Placeholder 2", (p) =>
    linked(p, 0, { url: "https://www.example.org/fy27-rates" }),
  );
  deck = withPiece(deck, 2, "Content Placeholder 2", (p) =>
    p.kind === "shape" && p.body !== undefined
      ? {
          ...p,
          body: {
            ...p.body,
            paras: [...p.body.paras, para("See the next steps", 1, { link: { slide: last } })],
          },
        }
      : p,
  );
  const third = Math.floor(slides.length / 3);
  return {
    deck: {
      ...deck,
      sections: [
        { name: "Why", slides: slides.slice(0, third).map((_, i) => i) },
        { name: "Costs", slides: slides.slice(third, 2 * third).map((_, i) => third + i) },
        { name: "Next steps", slides: slides.slice(2 * third).map((_, i) => 2 * third + i) },
      ],
      customShows: [{ name: "Short version", slides: [0, 1, last] }],
    },
  };
}
