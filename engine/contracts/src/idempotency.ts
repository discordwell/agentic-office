// The idempotency key: the same operations in one proposal get one key, whatever the note or the base.
import { createHash } from "node:crypto";
import type {
  DocOp,
  IdempotencyKey,
  LinkTarget,
  NewBlock,
  PageSetup,
  ProposalId,
  SpanRef,
  TypedSpan,
} from "@agentic-office/types";
import type { OpBatch } from "./ops.ts";

type Of<K extends DocOp["op"]> = Extract<DocOp, { readonly op: K }>;

const reviewed = (op: Of<"review_revisions">): unknown[] => {
  const s = op.select;
  const by =
    s.by === "keys"
      ? [...s.keys].sort()
      : s.by === "author"
        ? [s.author]
        : s.by === "turn"
          ? [s.author, s.date]
          : [];
  return [op.op, op.choice, s.by, by];
};

/** The looks of a paragraph whose own value a format may take off (null), which no default of an absent one says. */
const OWN_LOOKS = [
  "spaceBefore",
  "spaceAfter",
  "lineSpacing",
  "keepWithNext",
  "keepLines",
  "align",
  "pageBreakBefore",
  "border",
  "shade",
] as const;
const takenOff = (op: Of<"set_paragraph">): unknown[] => {
  const off = OWN_LOOKS.filter((k) => op[k] === null);
  return off.length === 0 ? [] : [["off", ...off]];
};

/** Every field in a fixed order, absent optionals as their defaults, so two spellings of one operation hash alike. */
/** A paragraph format's own indent and tab stops, where it names them. */
const ownKey = (op: Of<"set_paragraph">): unknown[] => [
  ...(op.indent === undefined ? [] : [["indent", op.indent]]),
  ...(op.tabs === undefined ? [] : [["tabs", op.tabs]]),
];

const NORMALIZE: { readonly [K in DocOp["op"]]: (op: Of<K>) => unknown[] } = {
  replace_text: (op) => [
    ...span(op).slice(0, 3),
    op.replace,
    op.occurrence ?? null,
    op.exact ?? false,
    ...marked(op.marks),
    ...(op.words === undefined ? [] : [["words", op.words]]),
  ],
  insert_blocks: (op) => [op.op, op.where, op.anchor, op.blocks.map(block)],
  delete_blocks: (op) => [op.op, op.targets.map((t) => [t.anchor, t.expect])],
  revert_ops: (op) => [op.op, [...op.ops]],
  review_revisions: reviewed,
  add_comment: (op) => [...span(op), op.text],
  reply_comment: (op) => [op.op, op.anchor, op.comment, op.occurrence ?? null, op.text, op.key ?? null],
  resolve_comment: (op) => [op.op, op.anchor, op.comment, op.occurrence ?? null, op.key ?? null, op.reopen ?? false],
  delete_comment: (op) => [op.op, op.anchor, op.comment, op.occurrence ?? null, op.key ?? null],
  reword_comment: (op) => [op.op, op.anchor, op.key, op.text],
  set_style: (op) => [op.op, op.anchor, op.style, op.clear ?? false],
  set_list: (op) => [
    op.op,
    op.anchor,
    op.like ?? null,
    op.level ?? null,
    op.remove ?? false,
    ...(op.keepIndent === true ? ["keep indent"] : []),
    ...(op.kind === undefined ? [] : [op.kind]),
    ...(op.outline === undefined ? [] : [[...op.outline]]),
    ...(op.form === undefined ? [] : [{ form: op.form }]),
    ...(op.fresh === true ? ["fresh"] : []),
  ],
  set_paragraph: (op) => [
    op.op,
    op.anchor,
    [op.spaceBefore, op.spaceAfter, op.lineSpacing, op.keepWithNext, op.align].map(
      (x) => x ?? null,
    ),
    op.toStyle ?? false,
    ...(op.ofStyle === undefined ? [] : [["of", op.ofStyle]]),
    ...(op.font === undefined && op.size === undefined ? [] : [[op.font ?? null, op.size ?? null]]),
    ...(op.fonts === undefined
      ? []
      : [["fonts", op.fonts.latin ?? null, op.fonts.eastAsia ?? null, op.fonts.complex ?? null]]),
    ...(op.color === undefined && op.bold === undefined && op.italic === undefined
      ? []
      : [["look", op.color ?? null, op.bold ?? null, op.italic ?? null]]),
    ...(op.border === undefined && op.borderColor === undefined && op.shade === undefined
      ? []
      : [[op.border ?? null, op.borderColor ?? null, op.shade ?? null]]),
    ...(op.pageBreakBefore === undefined ? [] : [["page", op.pageBreakBefore]]),
    ...(op.keepLines === undefined ? [] : [["lines", op.keepLines]]),
    ...(op.language === undefined ? [] : [["language", op.language]]),
    ...ownKey(op),
    ...takenOff(op),
  ],
  set_table: (op) => [
    op.op,
    op.anchor,
    op.tableStyle ?? null,
    op.borders ?? null,
    ...(op.breakAcrossPages === undefined ? [] : [op.breakAcrossPages]),
    ...(op.widths === undefined ? [] : [["widths", ...op.widths]]),
    ...(op.headerRow === undefined ? [] : [["header", op.headerRow]]),
    ...(op.width === undefined ? [] : [["width", op.width]]),
    ...(op.fixedColumns === undefined ? [] : [["fixed", op.fixedColumns]]),
    ...(op.gutter === undefined ? [] : [["gutter", op.gutter]]),
    ...(op.rowHeight === undefined ? [] : [["height", op.rowHeight]]),
    ...(op.cells === undefined
      ? []
      : [["cells", ...op.cells.map((c) => [
          c.anchor,
          c.fill ?? null,
          c.merge ?? null,
          ...(c.span === undefined ? [] : [c.span, ...(c.then ?? []).map((x) => [x.text, x.fill ?? null, ...marked(x.marks)])]),
        ])]]),
  ],
  format_runs: (op) => [
    op.op,
    op.anchor,
    op.expect ?? null,
    op.occurrence ?? null,
    op.exact ?? false,
    [op.bold, op.italic, op.underline, op.strike, op.script].map((x) => x ?? null),
    op.characterStyle === undefined ? "keep" : op.characterStyle,
    op.clear ?? false,
    ...([op.color, op.highlight, op.font, op.size].every((x) => x === undefined)
      ? []
      : [[op.color, op.highlight, op.font, op.size].map((x) => (x === undefined ? "keep" : x))]),
    ...(op.fonts === undefined
      ? []
      : [["fonts", op.fonts.latin, op.fonts.eastAsia, op.fonts.complex].map((x) => (x === undefined ? "keep" : x))]),
    ...(op.language === undefined ? [] : [["language", op.language]]),
    ...(op.mark === true ? ["mark"] : []),
    ...(op.link === undefined ? [] : [["link", op.link]]),
  ],
  fill_slot: (op) => [
    op.op,
    op.by,
    op.name,
    op.occurrence ?? null,
    op.text ?? null,
    op.blocks?.map(block) ?? null,
  ],
  fill_place: (op) => [op.op, op.anchor, op.place, op.text],
  set_field: (op) => [op.op, op.anchor, op.field, op.nth ?? 1, op.value, op.day ?? null],
  repeat_item: (op) => [op.op, op.anchor, op.item, op.nth ?? 1, op.as ?? null],
  insert_note: (op) => [...span(op), op.kind, op.blocks.map(block)],
  set_link: (op) => [
    ...span(op),
    op.target === null ? null : target(op.target),
    ...(op.split === true ? ["split"] : []),
  ],
  set_control: (op) => [
    ...span(op),
    op.control === null ? null : [op.control.tag, op.control.title ?? null],
  ],
  add_bookmark: (op) => [...span(op), op.name],
  set_custom_xml: (op) => [op.op, op.namespace, op.key, op.value],
  set_check: (op) => [op.op, op.anchor, op.box, op.checked],
  set_alt: (op) => [op.op, op.anchor, op.picture, op.text],
  make_style: (op) => [op.op, op.name, op.like],
  set_picture: (op) => [op.op, op.anchor, op.picture, op.width ?? null, op.height ?? null, op.image ?? null, op.svg ?? null],
  set_chart: (op) => [
    op.op,
    op.anchor,
    op.picture,
    op.title === undefined ? [] : [op.title],
    op.categories ?? null,
    op.series?.map((s) => [s.name, s.values, s.x ?? null]) ?? null,
  ],
  set_equation: (op) => [op.op, op.anchor, op.equation, op.text],
  set_ref: (op) => [op.op, op.anchor, op.ref, op.shown, ...(op.caption ? [op.caption.nth, op.caption.of] : [])],
  set_box: (op) => [op.op, op.anchor, op.words.map((w) => [w.paragraph, w.was, w.text])],
  update_toc: (op) => [
    op.op,
    op.pages?.map((p) => [p.anchor, p.page]) ?? null,
    JSON.stringify(op.held ?? null),
  ],
  set_properties: (op) => [
    op.op,
    op.title ?? null,
    op.author ?? null,
    op.lastModifiedBy ?? null,
    op.company ?? null,
    // Only when present, so an op without them keeps the key it had.
    ...(op.language === undefined ? [] : [op.language]),
    ...(op.subject === undefined ? [] : [["subject", op.subject]]),
    ...(op.manager === undefined ? [] : [["manager", op.manager]]),
    ...(op.keywords === undefined ? [] : [["keywords", op.keywords]]),
    ...(op.description === undefined ? [] : [["description", op.description]]),
    ...(op.category === undefined ? [] : [["category", op.category]]),
    ...(op.unmark === undefined ? [] : [["unmark", op.unmark.map((m) => [m.language, m.from])]]),
    ...(op.editing === undefined ? [] : [["editing", op.editing]]),
  ],
  set_section: (op) => [
    op.op,
    op.anchor,
    setupKey(op),
    ...(op.make === undefined ? [] : [op.make.map((m) => [m.which, m.pages, ...(m.copy === true ? ["copy"] : [])])]),
    ...(op.keepWidths === undefined ? [] : [["keep widths", ...op.keepWidths]]),
    ...(op.after === undefined ? [] : ["after"]),
    ...(op.start === undefined ? [] : [["start", op.start]]),
  ],
};

/** A section's page setup in a fixed order. */
const setupKey = (s: PageSetup): unknown[] => [
  s.orientation ?? null,
  s.paper === undefined ? null : [...s.paper],
  s.margins === undefined
    ? null
    : [s.margins.top, s.margins.right, s.margins.bottom, s.margins.left].map((x) => x ?? null),
  s.columns ?? null,
  s.linked ?? false,
  // Only when present, so a setup without them keeps its key.
  ...(s.own === undefined ? [] : [s.own]),
  ...(s.firstPage === undefined ? [] : [["first", s.firstPage]]),
  ...(s.pageNumbersFrom === undefined ? [] : [["numbers", s.pageNumbersFrom]]),
];

function normalize(op: DocOp): unknown[] {
  // The table is keyed by op, so each entry takes its own op; TypeScript cannot follow the key to the entry.
  return (NORMALIZE[op.op] as (o: DocOp) => unknown[])(op);
}

function span(op: SpanRef & { readonly op: string }): unknown[] {
  return [op.op, op.anchor, op.expect, op.occurrence ?? null, op.exact ?? false];
}

/** An op's marked spans, added only when it has some, so an unmarked op keeps its key. */
const marked = (spans: readonly TypedSpan[] | undefined): unknown[] =>
  spans === undefined || spans.length === 0
    ? []
    : [
        spans.map((s) => [
          s.from,
          s.to,
          [...s.marks],
          ...(s.side === undefined ? [] : [s.side]),
        ]),
      ];

const target = (t: LinkTarget): unknown[] =>
  "url" in t ? ["url", t.url] : ["bookmark", t.bookmark];

/**
 * A paragraph without links normalizes as it did before links existed, so its key does not change; a row, a column
 * and a table add their fields.
 */
function block(b: NewBlock): unknown[] {
  const links = (b.links ?? []).map((l) => [l.expect, l.occurrence ?? null, target(l.target)]);
  const fields =
    b.text !== undefined && b.cells === undefined && b.rows === undefined
      ? [b.text, b.like ?? null]
      : [b.text ?? null, b.cells ?? null, b.rows ?? null, b.like ?? null];
  const cells = (b.cellMarks ?? []).some((m) => m.length > 0)
    ? [(b.cellMarks ?? []).map(marked)]
    : [];
  const copy = b.copy === true ? [b.moved === true ? "moved" : "copy"] : [];
  const fills = b.fills === undefined ? [] : [["fills", ...b.fills]];
  const like = b.cellsLike === undefined ? [] : [["cellsLike", ...b.cellsLike]];
  const covered = b.covered === undefined ? [] : [["covered", ...b.covered]];
  const leaves = b.leaves === undefined ? [] : [["leaves", ...b.leaves]];
  const merges = b.merges === undefined ? [] : [["merges", ...b.merges]];
  const section =
    b.section === undefined
      ? []
      : [
          [
            "section",
            b.section.start,
            b.section.setup === undefined ? null : setupKey(b.section.setup),
          ],
        ];
  const picture =
    b.picture === undefined
      ? []
      : [["picture", b.picture.image, b.picture.svg ?? null, b.picture.alt, b.picture.width ?? null]];
  const contents = b.contents === undefined ? [] : [["contents", "levels" in b.contents ? b.contents.levels : b.contents.captions]];
  const caption = b.caption === undefined ? [] : [["caption", b.caption.label ?? null]];
  return [
    ...(links.length === 0 ? fields : [...fields, links]),
    ...marked(b.marks),
    ...cells,
    ...copy,
    ...fills,
    ...like,
    ...covered,
    ...leaves,
    ...merges,
    ...section,
    ...picture,
    ...contents,
    ...caption,
  ];
}

/** One proposal's normalized operations as a key; a workbook's deriveSheetIdempotencyKey uses it too. */
export function keyOfNormalized(proposal: ProposalId, ops: readonly unknown[]): IdempotencyKey {
  const body = JSON.stringify([proposal, ops]);
  return createHash("sha256").update(body, "utf8").digest("hex") as IdempotencyKey;
}

/** Over the normalized operations, after input repairs. `note` and `base` are left out. */
export function deriveIdempotencyKey(proposal: ProposalId, batch: OpBatch): IdempotencyKey {
  return keyOfNormalized(proposal, batch.ops.map(normalize));
}
