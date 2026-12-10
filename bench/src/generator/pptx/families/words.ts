// The invented subjects a generated briefing speaks about. Counties, departments and figures are invented; no line
// names a real person.
import type { Draw } from "../../xlsx/random.ts";
import type { GPara, GRun, GTheme } from "../model.ts";

export interface DeckTopic {
  readonly subject: string;
  readonly dept: string;
  readonly why: readonly string[];
  readonly pays: readonly string[];
  readonly steps: readonly string[];
  readonly detail: readonly string[];
}

export const TOPICS: readonly DeckTopic[] = [
  {
    subject: "stormwater rate",
    dept: "Public Works",
    why: [
      "Pipes installed in the 1960s are failing",
      "State permit adds monitoring in 2027",
      "The fee has not changed since 2019",
      "Storm events now exceed the design flow",
      "Two basins need dredging before spring",
    ],
    pays: [
      "Pipe replacement, 4.2 miles a year",
      "Two new detention basins",
      "Permit compliance staff",
      "Inlet cleaning on a two-year cycle",
      "Mapping of every outfall",
    ],
    steps: [
      "Council vote on 28 October",
      "Public notice mailed by 15 November",
      "New rate takes effect 1 April 2027",
      "Appeals open for 30 days after the first bill",
      "Report to council on revenue after six months",
    ],
    detail: [
      "38 breaks in FY26, up from 21",
      "Monitoring at 14 outfalls",
      "Cost per home is $3.10 a month",
    ],
  },
  {
    subject: "transit service",
    dept: "Transit Authority",
    why: [
      "Ridership is back to 92% of 2019",
      "Route 7 runs over capacity at peak",
      "Twelve buses reach the end of their life",
      "Federal grant requires a 20% local match",
      "Evening service ends before shift changes",
    ],
    pays: [
      "Six electric buses",
      "Fifteen-minute service on Route 7",
      "Evening trips until 11 pm",
      "Shelters at 40 stops",
      "Real-time arrival signs",
    ],
    steps: [
      "Board review on 4 November",
      "Public hearing on 18 November",
      "Service change begins 12 January",
      "Rider survey after ninety days",
      "Budget amendment in March",
    ],
    detail: [
      "Peak loads of 64 riders",
      "Match of $1.4M from the levy",
      "Wait times fall by 6 minutes",
    ],
  },
  {
    subject: "library hours",
    dept: "Library District",
    why: [
      "Weekend visits rose 31% in two years",
      "Three branches close at 5 pm",
      "Study rooms are booked weeks ahead",
      "Staffing fell by four positions in 2024",
      "Summer reading doubled its sign-ups",
    ],
    pays: [
      "Sunday hours at three branches",
      "Two new librarians",
      "Evening homework help",
      "Bookable study rooms online",
      "A mobile branch for rural stops",
    ],
    steps: [
      "Trustee vote on 9 December",
      "Hiring opens in January",
      "Sunday hours start 1 March",
      "Visitor counts reported each quarter",
      "Review of the pilot in October",
    ],
    detail: [
      "Sunday visits of 410 on average",
      "Two branches over capacity",
      "Cost of $0.42 per visit",
    ],
  },
];

const THEMES: readonly GTheme[] = [
  {
    name: "Tolvey 2024",
    colors: {
      dk1: "000000",
      lt1: "FFFFFF",
      dk2: "22304A",
      lt2: "E7E6E6",
      accent1: "1F4E79",
      accent2: "C55A11",
      accent3: "70AD47",
      accent4: "FFC000",
      accent5: "5B9BD5",
      accent6: "A5A5A5",
      hlink: "0563C1",
      folHlink: "954F72",
    },
    major: "Cambria",
    minor: "Calibri",
  },
  {
    name: "Harbor Civic",
    colors: {
      dk1: "000000",
      lt1: "FFFFFF",
      dk2: "1B3A4B",
      lt2: "EEF2F4",
      accent1: "006D77",
      accent2: "E29578",
      accent3: "83C5BE",
      accent4: "FFB703",
      accent5: "457B9D",
      accent6: "8D99AE",
      hlink: "0563C1",
      folHlink: "954F72",
    },
    major: "Arial",
    minor: "Calibri",
  },
];

export const COUNTIES: readonly string[] = [
  "Tolvey County",
  "Tessan County",
  "Sedge Valley",
  "Brantby City",
];
const MONTHS = ["September", "October", "November", "December"];

export const themeFor = (d: Draw): GTheme => d.pick(THEMES);
export const dateFor = (d: Draw): string => `${d.int(2, 27)} ${d.pick(MONTHS)} 2026`;

export const run = (text: string, extra: Partial<GRun> = {}): GRun => ({ text, ...extra });
export const para = (text: string, level = 1, extra: Partial<GRun> = {}): GPara =>
  level === 1 ? { runs: [run(text, extra)] } : { runs: [run(text, extra)], level };

/** Three to five bullets from `pool`, the first followed by a sub-point from `detail` when `sub` is set. */
export function bullets(
  d: Draw,
  pool: readonly string[],
  detail: readonly string[],
  sub: boolean,
): GPara[] {
  const n = d.int(3, Math.min(5, pool.length));
  const chosen = d.shuffle(pool).slice(0, n);
  const out: GPara[] = [];
  chosen.forEach((t, i) => {
    out.push(para(t));
    if (sub && i === 0) out.push(para(d.pick(detail), 2));
  });
  return out;
}
