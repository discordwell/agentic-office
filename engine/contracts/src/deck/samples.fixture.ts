// One drawn reason of each deck refusal code, for the renderers' properties (results/samples.fixture.ts).
import type { AnchorId, ClassId } from "@agentic-office/types";
import type { CorrectedCall } from "@agentic-office/tools";
import type { PlaceholderName } from "./model-values.ts";
import type { DeckRefusal } from "./refusal.ts";

type Rnd = () => number;
type Table = { readonly [K in DeckRefusal["code"]]: () => Extract<DeckRefusal, { code: K }> };

/** Anchors of the FY27 briefing fixture. */
const ANCHORS = ["hhrv5n", "h50ryk", "g0k1mz", "cdtxct", "4cyxc2", "8t0cqf"] as const;
const pick = <T>(rnd: Rnd, xs: readonly T[]): T => xs[Math.floor(rnd() * xs.length)] as T;
const anchor = (rnd: Rnd): AnchorId => pick(rnd, ANCHORS) as AnchorId;

function style(rnd: Rnd, departure: boolean): CorrectedCall {
  const target = departure ? { anchor: anchor(rnd), expect: "Costs by fund" } : { class: "title" };
  return {
    tool: "deck.style",
    input: {
      base: 0,
      ops: [{ set: { size: 40 }, targets: [target], ...(departure ? { departure: true } : {}) }],
    },
  };
}

export function deckReasons(rnd: Rnd): Table {
  const a = anchor(rnd);
  const b = anchor(rnd);
  const two = (): readonly [CorrectedCall, CorrectedCall] => [style(rnd, false), style(rnd, true)];
  return {
    wrong_unit: () => ({
      code: "wrong_unit",
      anchor: a,
      is: pick(rnd, ["piece", "slide", "picture"] as const),
      wants: "a bullet, a paragraph or a cell",
      tool: pick(rnd, [null, "deck.slides"] as const),
      suggestion: rnd() < 0.5 ? null : { anchor: b, text: "Costs by fund", why: "nearby" },
    }),
    read_only_piece: () => ({
      code: "read_only_piece",
      anchor: a,
      why: pick(rnd, ["chart", "smartart", "alternate_content"] as const),
      capability: pick(rnd, [null, "chart_data", "smartart_text"] as const),
    }),
    would_depart: () => ({
      code: "would_depart",
      anchor: a,
      klass: "title" as ClassId,
      prop: "size",
      sent: "40 pt",
      classValue: "36 pt",
      members: 4,
      options: two(),
    }),
    off_theme: () => ({
      code: "off_theme",
      anchor: pick(rnd, [null, a] as const),
      what: "color",
      sent: "B04A0E",
      nearest: [{ slot: "accent2", rgb: "C55A11" }],
      options: [style(rnd, false)],
    }),
    font_not_in_deck: () => ({
      code: "font_not_in_deck",
      sent: "Papyrus",
      deckFaces: [{ name: "Georgia", drawnWith: "Liberation Serif", status: "substitute" }],
      options: [],
    }),
    class_not_found: () => ({
      code: "class_not_found",
      given: "titles",
      classes: [{ id: "title" as ClassId, label: "heading font, 36 pt, dk2, left" }],
    }),
    group_shares_box: () => ({
      code: "group_shares_box",
      group: a,
      box: b,
      others: 1,
      options: two(),
    }),
    group_member: () => ({ code: "group_member", anchor: a, group: b, options: two() }),
    outside_group_box: () => ({
      code: "outside_group_box",
      anchor: a,
      group: b,
      groupBox: "x 9.20 y 5.60 w 3.40 h 1.10",
    }),
    would_leave_slide: () => ({
      code: "would_leave_slide",
      anchor: a,
      box: "x 25.40 y 2.00 w 3.40 h 1.10",
      slide: "13.33 × 7.50 in",
    }),
    connected_piece: () => ({ code: "connected_piece", anchor: a, connectors: [b] }),
    layout_not_found: () => ({
      code: "layout_not_found",
      layout: "Title & Content",
      candidates: ["Title and Content", "Two Content"],
    }),
    placeholder_not_found: () => ({
      code: "placeholder_not_found",
      layout: "Two Content",
      name: "body",
      placeholders: ["title", "left", "right"],
    }),
    placeholder_unmapped: () => ({
      code: "placeholder_unmapped",
      anchor: a,
      layout: "Title Only",
      free: [],
    }),
    empty_placeholder: () => ({
      code: "empty_placeholder",
      slide: a,
      placeholder: b,
      name: "content" as PlaceholderName,
    }),
    would_break_links: () => ({
      code: "would_break_links",
      slide: a,
      links: [{ from: b, slide: 2, kind: pick(rnd, ["hyperlink", "zoom", "comment"] as const) }],
    }),
    animation_shared: () => ({ code: "animation_shared", anchor: a, targets: [b] }),
    last_slide: () => ({ code: "last_slide", slide: a }),
    image_unreadable: () => ({
      code: "image_unreadable",
      image: "new-culvert.heic",
      why: pick(rnd, ["format", "not_found", "too_large"] as const),
      files: ["new-culvert.jpg"],
    }),
    alt_text_needed: () => ({
      code: "alt_text_needed",
      anchor: a,
      oldAlt: "Collapsed culvert on Mill Road",
    }),
    level_out_of_range: () => ({ code: "level_out_of_range", anchor: a, level: 11, max: 9 }),
    chart_not_editable: () => ({
      code: "chart_not_editable",
      anchor: a,
      why: pick(rnd, ["linked", "kind", "pie"] as const),
      detail: "its data is linked to a workbook outside the file",
    }),
  };
}
