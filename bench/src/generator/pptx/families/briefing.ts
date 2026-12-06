// The briefing: a council work-session deck of any size, the base of every other family and the starter content a
// new deck is checked against. Slide 1 is the title slide; the rest cycle through bullets, two columns with a
// picture, a table, a chart beside bullets and a section header, and the last is "Next steps".
import { draw, type Draw } from "../../xlsx/random.ts";
import { box, type GDeck, type GMedia, type GPara, type GPiece, type GSlide } from "../model.ts";
import { bullets, COUNTIES, dateFor, para, themeFor, TOPICS, type DeckTopic } from "./words.ts";

export interface BriefingOptions {
  readonly seed: number;
  /** At least 3. */
  readonly slides: number;
  /** Section Header slides in the cycle; true when absent. */
  readonly sectionHeaders?: boolean;
}

const KINDS = ["bullets", "two", "table", "bullets", "chart", "section"] as const;
type Kind = (typeof KINDS)[number] | "next";

const TITLES: Readonly<Record<Exclude<Kind, "section" | "next">, readonly string[]>> = {
  bullets: [
    "What the fee pays for",
    "Why rates change",
    "What we heard",
    "Where the money goes",
    "Risks",
  ],
  two: ["Why rates change", "Condition of the system", "What residents see", "Before and after"],
  table: ["Costs by fund", "Budget by year", "Revenue by source"],
  chart: ["Revenue by year", "Trend since 2022", "Demand by month"],
};

export const title = (text: string): GPiece => ({
  kind: "shape",
  name: "Title 1",
  ph: { type: "title", idx: 0 },
  body: { paras: [para(text)] },
});
export const content = (name: string, idx: number, paras: readonly GPara[]): GPiece => ({
  kind: "shape",
  name,
  ph: { type: "obj", idx },
  body: { paras },
});

function money(d: Draw): string {
  return `$${(d.int(40, 420) / 100).toFixed(2)}M`;
}

function tableRows(d: Draw): string[][] {
  const funds = d.shuffle(["Water", "Sewer", "Storm", "General", "Transit"]).slice(0, 3);
  return [
    ["Fund", "FY26", "FY27", "Change"],
    ...funds.map((f) => {
      const a = d.int(80, 400);
      const b = a + d.int(4, 40);
      return [
        f,
        `$${(a / 100).toFixed(2)}M`,
        `$${(b / 100).toFixed(2)}M`,
        `${(((b - a) / a) * 100).toFixed(1)}%`,
      ];
    }),
  ];
}

interface Build {
  readonly d: Draw;
  readonly topic: DeckTopic;
  readonly media: GMedia[];
  readonly charts: GDeck["charts"][number][];
}

function contentSlide(b: Build, kind: Kind, n: number): GSlide {
  const { d, topic } = b;
  const notes =
    n % 3 === 0 ? { notes: [`Figures from the FY26 ${topic.dept.toLowerCase()} plan.`] } : {};
  switch (kind) {
    case "bullets":
      return {
        layout: "Title and Content",
        pieces: [
          title(d.pick(TITLES.bullets)),
          content("Content Placeholder 2", 1, bullets(d, topic.pays, topic.detail, d.next() < 0.5)),
        ],
        ...notes,
      };
    case "two": {
      b.media.push({ w: 48, h: 32, bands: ["5B9BD5", "1F4E79", "A5A5A5"] });
      return {
        layout: "Two Content",
        pieces: [
          title(d.pick(TITLES.two)),
          content("Content Placeholder 2", 1, bullets(d, topic.why, topic.detail, true)),
          {
            kind: "picture",
            name: "Picture 3",
            ph: { type: "obj", idx: 2 },
            box: box(6.75, 2.0, 5.67, 3.78),
            media: b.media.length - 1,
            alt: `Photo for ${topic.subject}`,
          },
        ],
        ...notes,
      };
    }
    case "table":
      return {
        layout: "Title and Content",
        pieces: [
          title(d.pick(TITLES.table)),
          {
            kind: "table",
            name: "Table 2",
            ph: { type: "obj", idx: 1 },
            box: box(0.92, 2.0, 11.5, 2.4),
            rows: tableRows(d),
          },
        ],
        ...notes,
      };
    case "chart": {
      const years = ["FY24", "FY25", "FY26", "FY27"];
      b.charts.push({
        title: d.pick(TITLES.chart),
        categories: years,
        series: [
          { name: "Revenue", values: years.map(() => d.int(120, 400) / 100) },
          { name: "Cost", values: years.map(() => d.int(100, 380) / 100) },
        ],
      });
      return {
        layout: "Two Content",
        pieces: [
          title(b.charts[b.charts.length - 1]?.title ?? "Trend"),
          content("Content Placeholder 2", 1, bullets(d, topic.pays, topic.detail, false)),
          {
            kind: "chart",
            name: "Chart 3",
            ph: { type: "obj", idx: 2 },
            box: box(6.75, 2.0, 5.67, 4.76),
            chart: b.charts.length - 1,
            alt: "Revenue and cost by year",
          },
        ],
        ...notes,
      };
    }
    case "section":
      return {
        layout: "Section Header",
        pieces: [
          title(d.pick(["Costs and next steps", "What changes", "The plan"])),
          {
            kind: "shape",
            name: "Text Placeholder 2",
            ph: { type: "body", idx: 1 },
            body: { paras: [para(`${money(d)} over five years`)] },
          },
        ],
      };
    case "next":
      return {
        layout: "Title and Content",
        pieces: [
          title("Next steps"),
          content("Content Placeholder 2", 1, bullets(d, topic.steps, topic.detail, false)),
        ],
        notes: ["Bring the mailing proof to the meeting."],
      };
  }
}

export function briefing(o: BriefingOptions): GDeck {
  const d = draw(o.seed);
  const topic = d.pick(TOPICS);
  const county = d.pick(COUNTIES);
  const theme = themeFor(d);
  const b: Build = { d, topic, media: [], charts: [] };
  const deckTitle = `FY27 ${topic.subject} briefing`;
  const slides: GSlide[] = [
    {
      layout: "Title Slide",
      pieces: [
        {
          kind: "shape",
          name: "Title 1",
          ph: { type: "ctrTitle", idx: 0 },
          body: { paras: [para(deckTitle)] },
        },
        {
          kind: "shape",
          name: "Subtitle 2",
          ph: { type: "subTitle", idx: 1 },
          body: { paras: [para(`${county} ${topic.dept} · Council work session, ${dateFor(d)}`)] },
        },
      ],
    },
  ];
  const kinds = o.sectionHeaders === false ? KINDS.filter((k) => k !== "section") : KINDS;
  for (let i = 1; i < Math.max(3, o.slides) - 1; i++)
    slides.push(contentSlide(b, kinds[(i - 1) % kinds.length] ?? "bullets", i));
  slides.push(contentSlide(b, "next", slides.length));
  const half = Math.ceil(slides.length / 2);
  return {
    title: deckTitle,
    theme,
    sectionTitleSize: 40,
    slides,
    ...(slides.length >= 6
      ? {
          sections: [
            { name: "Why", slides: slides.slice(0, half).map((_, i) => i) },
            { name: "Costs and next steps", slides: slides.slice(half).map((_, i) => half + i) },
          ],
        }
      : {}),
    charts: b.charts,
    media: b.media,
  };
}
