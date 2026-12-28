// What a deck refusal says: the code, what is there now, and every option as a whole call. results/reason.ts spreads
// these into its table, so each code renders through the one refusal renderer. Tool names are canonical
// ("deck.style"); a renderer for the caller's surface rewrites them.
import type { CorrectedCall } from "@agentic-office/tools";
import type { Capability, DeckCapability } from "../refusal-fields.ts";
import { drop, keep, type Line } from "../results/text.ts";
import type { DeckRefusal } from "./refusal.ts";

type Of<K extends DeckRefusal["code"]> = Extract<DeckRefusal, { readonly code: K }>;

export const DECK_CAPABILITIES: { readonly [K in DeckCapability & Capability]: string } = {
  chart_data: "changing a chart's data",
  smartart_text: "changing SmartArt text",
  add_piece: "adding a picture, a shape other than a text box, or media",
  svg_image: "placing an SVG image",
  group: "grouping or ungrouping pieces",
  cross_master_layout: "moving a slide onto another master's layout",
  master_edit: "editing a master or a layout as an object",
  animation_write: "writing animations or transitions",
  connector_reroute: "rerouting a connector",
  section_edit: "adding, renaming or deleting sections",
  rotated_resize: "resizing a piece turned by other than a right angle",
  table_merge: "adding, deleting or moving a row or column through merged table cells",
};

/** What wrong_unit says a unit is, as a read names it. */
const UNIT_WORDS: { readonly [K in Of<"wrong_unit">["is"]]: string } = {
  slide: "a slide",
  piece: "a piece",
  member: "a member of a group",
  bullet_group: "a group of bullets",
  paragraph: "a paragraph",
  cell: "a table cell",
  notes: "the notes",
  text: "a box of text",
  picture: "a picture",
  table: "a table",
  group: "a group",
  shape: "a shape",
  connector: "a connector",
  chart: "a chart",
  smartart: "a SmartArt graphic",
  media: "a video or sound",
  ole: "an embedded object",
  ink: "ink",
  other: "a piece",
};

const call = (c: CorrectedCall): string => `${c.tool} ${JSON.stringify(c.input)}`;
const options = (cs: readonly CorrectedCall[]): Line[] =>
  cs.length === 0 ? [] : [keep("send one of:"), ...cs.map((c) => keep(`  ${call(c)}`))];
const list = (label: string, xs: readonly string[]): Line[] =>
  xs.length === 0 ? [] : [keep(`${label}: ${xs.join(", ")}`)];
const anchors = (xs: readonly string[]): string => xs.map((a) => `{${a}}`).join(", ");
const quoted = (xs: readonly string[]): string[] => xs.map((x) => `"${x}"`);

export const DECK_LINES: { readonly [K in DeckRefusal["code"]]: (r: Of<K>) => Line[] } = {
  wrong_unit: (r) => [
    keep(`wrong_unit: {${r.anchor}} is ${UNIT_WORDS[r.is]}; this call takes ${r.wants}.`),
    ...(r.tool === null ? [] : [keep(`${r.tool} takes it.`)]),
    ...(r.suggestion === null
      ? []
      : [
          keep(
            `the paragraph there that holds your words: {${r.suggestion.anchor}} "${r.suggestion.text}"`,
          ),
        ]),
  ],
  read_only_piece: (r) => [
    keep(
      `read_only_piece: {${r.anchor}} is ${r.why.replace("_", " ")}, kept as is: no tool here changes it.`,
    ),
  ],
  would_depart: (r) => [
    keep(
      `would_depart: {${r.anchor}} would be ${r.sent}; class ${r.klass} is ${r.classValue} on ${r.members} other ${r.members === 1 ? "piece" : "pieces"}.`,
    ),
    ...options(r.options),
  ],
  off_theme: (r) => [
    keep(
      `off_theme: ${r.sent} is not a colour of the theme${r.anchor === null ? "" : ` for {${r.anchor}}`}.`,
    ),
    ...list(
      "nearest slots",
      r.nearest.map((x) => `${x.slot} ${x.rgb}`),
    ),
    ...options(r.options),
  ],
  font_not_in_deck: (r) => [
    keep(`font_not_in_deck: the deck uses no face "${r.sent}".`),
    ...list(
      "the deck's faces",
      r.deckFaces.map((f) => f.name),
    ),
    ...options(r.options),
  ],
  class_not_found: (r) => [
    keep(`class_not_found: the deck has no class "${r.given}".`),
    ...r.classes.map((c) => drop(`  ${c.id}: ${c.label}`)),
  ],
  group_shares_box: (r) => [
    keep(
      `group_shares_box: the bullets {${r.group}} share box {${r.box}} with ${r.others} other ${r.others === 1 ? "unit" : "units"}.`,
    ),
    ...options(r.options),
  ],
  group_member: (r) => [
    keep(`group_member: {${r.anchor}} is a member of group {${r.group}}.`),
    ...options(r.options),
  ],
  outside_group_box: (r) => [
    keep(
      `outside_group_box: {${r.anchor}} would leave its group {${r.group}}, at ${r.groupBox}${r.past === undefined ? "" : `: it would sit ${r.past}`}.`,
    ),
  ],
  would_leave_slide: (r) => [
    keep(
      `would_leave_slide: {${r.anchor}} would sit wholly off the slide, at ${r.box}; the slide is ${r.slide}.`,
    ),
  ],
  connected_piece: (r) => [
    keep(`connected_piece: connectors ${anchors(r.connectors)} are attached to {${r.anchor}}.`),
  ],
  layout_not_found: (r) => [
    keep(`layout_not_found: no layout "${r.layout}" in this master.`),
    ...list("layouts", quoted(r.candidates)),
  ],
  placeholder_not_found: (r) => [
    keep(`placeholder_not_found: layout "${r.layout}" has no placeholder "${r.name}".`),
    ...list("its placeholders", quoted(r.placeholders)),
  ],
  placeholder_unmapped: (r) => [
    keep(`placeholder_unmapped: {${r.anchor}} has no placeholder in "${r.layout}" to go to.`),
    ...list("free placeholders", quoted(r.free)),
  ],
  empty_placeholder: (r) => [
    keep(
      `empty_placeholder: slide {${r.slide}} has an empty ${r.name} placeholder {${r.placeholder}}. New text goes there, so it takes the layout's place and the deck's classes.`,
    ),
  ],
  would_break_links: (r) => [
    keep(
      `would_break_links: ${r.links.length} ${r.links.length === 1 ? "link points" : "links point"} at slide {${r.slide}}.`,
    ),
    ...r.links.map((l) => keep(`  {${l.from}} on slide ${l.slide}: ${l.kind.replace("_", " ")}`)),
  ],
  animation_shared: (r) => [
    keep(`animation_shared: an animation of {${r.anchor}} also animates ${anchors(r.targets)}.`),
  ],
  last_slide: (r) => [keep(`last_slide: {${r.slide}} is the deck's last slide.`)],
  image_unreadable: (r) => [
    keep(`image_unreadable: ${IMAGE_WHY[r.why](`"${r.image}"`)}.`),
    ...(r.why === "not_found" ? list("The nearest names there are", quoted(r.files)) : []),
  ],
  alt_text_needed: (r) => [
    keep(`alt_text_needed: {${r.anchor}} has alt text "${r.oldAlt}". Send \`alt\`, or "keep".`),
  ],
  level_out_of_range: (r) => [
    keep(`level_out_of_range: level ${r.level} for {${r.anchor}}; levels run from 1 to ${r.max}.`),
  ],
  chart_not_editable: (r) => [
    keep(`chart_not_editable: {${r.anchor}}: ${r.detail}.`),
    keep(CHART_KEPT[r.why]),
  ],
};

/** Why an image is not placed, and what to do. */
const IMAGE_WHY: { readonly [K in Of<"image_unreadable">["why"]]: (image: string) => string } = {
  not_found: (image) => `there is no file ${image}`,
  format: (image) => `${image} does not read as a PNG, JPEG or GIF, the images a slide takes: make one of it and name that`,
  svg: (image) => `${image} is an SVG, which a slide takes no picture from: make a PNG of it and name that`,
  too_large: (image) => `${image} is over 25 MB: make a smaller image of it and name that`,
  linked: (image) => `the picture ${image} is a link to a file outside the deck, so no image takes its place: delete it and add a new one`,
};

/** What to send instead, by why a chart's data was kept. */
const CHART_KEPT: { readonly [K in Of<"chart_not_editable">["why"]]: string } = {
  linked:
    "its points come from a workbook outside this file that PowerPoint reloads: ask the user to change that workbook; doc.edit still changes its title.",
  formula:
    "the workbook computes that cell: ask the user, or set the series that cell does not feed.",
  workbook:
    "its own workbook cannot be written: ask the user to edit the chart's data in PowerPoint.",
  kind: "doc.edit still changes its words; deck.chart add makes a new bar, column, line, pie or scatter chart.",
  plots: "send only the values of series it has, with no new series and the same categories.",
  layout: "send only the values of series it has, with the same categories.",
  pie: "a pie draws one series: set that series' values, or add a column chart with deck.chart.",
  names: "give each series a name that no other has, whatever its capitals.",
  x: "give all its series the same x values.",
  cells: "send only the values of its other series, with the same categories.",
};
