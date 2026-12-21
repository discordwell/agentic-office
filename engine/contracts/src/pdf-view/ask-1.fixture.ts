// The one PdfApplied and PdfCard the renderers are held to: ask 1's ten fills of the stormwater waiver form.
import type {
  AnchorId,
  CallId,
  DraftRev,
  IdempotencyKey,
  OpId,
  SigKey,
} from "@agentic-office/types";
import type { PdfCard } from "../pdf/card.ts";
import type { PdfRepairRule } from "../pdf/receipt-notes.ts";
import type { PdfApplied } from "../pdf/receipt.ts";

const a = (s: string): AnchorId => s as AnchorId;
const actor = {
  principal: "dana",
  kind: "agent",
  author: "ao agent (Iris Harrowden)",
} as const;

/** Each filled field: anchor, label, full name, after, stored, and a repair as [rule, sent]. */
const FILLED: readonly (readonly [
  string,
  string,
  string,
  string,
  string,
  readonly [PdfRepairRule, string] | null,
])[] = [
  [
    "cae4zw",
    "1. Property owner name",
    "P1[0].OwnerName",
    '"Iris Harrowden"',
    "Iris Harrowden",
    null,
  ],
  [
    "sfe3n5",
    "2. Mailing address",
    "P1[0].MailAddr",
    '"418 Alder Way / Tolvey, OR 97301" (2 lines)',
    "418 Alder Way\nTolvey, OR 97301",
    null,
  ],
  [
    "knhxxt",
    "3. Parcel number",
    "P1[0].Parcel",
    '"12-345-678"',
    "12-345-678",
    ["mask_applied", "12345678"],
  ],
  ["g6xtcs", "4. ZIP code", "P1[0].Zip", '"97301", in 5 boxes', "97301", null],
  [
    "mkgds4",
    "5. Daytime phone",
    "P1[0].Phone",
    '"(503) 555-0142"',
    "(503) 555-0142",
    ["format_applied", "503-555-0142"],
  ],
  ["hyy7x1", "7a. Wages", "P1[0].Wages", '"$1,240.00"', "1240.00", ["format_applied", "1240"]],
  ["19paha", "7b. Benefits", "P1[0].Benefits", '"$600.00"', "600.00", ["format_applied", "600"]],
  ["xxe706", "8. Reason for waiver", "P2[0].Reason", "Low income [LI]", "LI", null],
  ["96m670", "9. Waiver percent", "P2[0].Percent", "50%", "50%", null],
  ["mfzr3f", "Date", "P2[0].Date", '"12/01/2026"', "12/01/2026", ["format_applied", "2026-12-01"]],
];
const full = (name: string): string => `form1[0].${name}[0]`;

export const ASK_1_APPLIED: PdfApplied = {
  format: "pdf",
  outcome: "applied",
  call: "c1" as CallId,
  key: "0".repeat(64) as IdempotencyKey,
  replayed: false,
  actor,
  mode: "direct",
  via: "core",
  write: "appended",
  asked: FILLED.map(([anchor], i) => ({
    op: (i + 1) as OpId,
    kind: "fill" as const,
    target: anchor,
  })),
  draft: { before: 0 as DraftRev, after: 1 as DraftRev },
  fields: FILLED.map(([anchor, label, name, after, stored], i) => ({
    op: (i + 1) as OpId,
    anchor: a(anchor),
    label,
    fullName: full(name),
    page: name.startsWith("P1") ? 1 : 2,
    before: anchor === "xxe706" ? "none chosen" : "empty",
    after,
    stored,
    repaired: FILLED[i]?.[5]?.[0] ?? null,
    skipped: false,
    guard: "empty" as const,
    xfaShared: [],
  })),
  shared: [],
  cut: [],
  resized: [],
  wrapped: [],
  widened: [],
  restored: [],
  belowPrinted: [],
  underPrint: [],
  overRules: [],
  // The total's $0.00, which the fill works out again, is a held value it replaces; the signed file keeps it.
  withdrawn: "kept_signed",
  replaced: [a("frhb2y")],
  folded: false,
  computed: [
    {
      anchor: a("frhb2y"),
      label: "7c. Total (add lines 7a and 7b)",
      fullName: full("P1[0].Total"),
      before: "$0.00",
      after: "$1,840.00",
      stored: "1840.00",
      of: [a("hyy7x1"), a("19paha")],
    },
  ],
  notComputed: [
    {
      anchor: a("05vjqn"),
      label: "Waiver amount",
      fullName: full("P2[0].Amount"),
      shown: "$0.00",
      reads: [a("96m670"), a("frhb2y")],
    },
  ],
  secondLayer: { state: "in_step", fields: 11 },
  annotations: [],
  stamps: [],
  answers: [],
  pages: null,
  marks: [],
  marksElsewhere: [],
  readBack: { pdfium: 11, pdfjs: 11, of: 11 },
  written: { prefixBytes: 23_164, objects: 26 },
  signatures: [
    {
      sig: "71" as SigKey,
      kind: "certification",
      signer: "Tolvey County Clerk (test)",
      state: "bytes_unchanged",
      family: "fill",
      locks: false,
      annotated: false,
    },
  ],
  drawnIn: ["Helv 10"],
  surfaces: [
    ...[1, 2, 3].map(
      (page) => ({ surface: { page }, state: "proven_unchanged", proof: "bytes_equal" }) as const,
    ),
    { surface: { named: "fields", count: 6 }, state: "proven_unchanged", proof: "values_equal" },
    { surface: { named: "notes", count: 1 }, state: "proven_unchanged", proof: "bytes_equal" },
    { surface: { named: "bookmarks", count: 2 }, state: "proven_unchanged", proof: "bytes_equal" },
    {
      surface: { named: "metadata", count: null },
      state: "proven_unchanged",
      proof: "bytes_equal",
    },
  ],
  notes: FILLED.flatMap(([anchor, , , , stored, repair]) =>
    repair === null
      ? []
      : [
          {
            note: "pdf_repaired" as const,
            target: anchor,
            sent: repair[1],
            stored,
            rule: repair[0],
          },
        ],
  ),
  changedSinceBase: [],
  turn: {
    draft: 1 as DraftRev,
    landed: 10,
    reverted: 0,
    displaced: [],
    openRefusals: [],
    unknownCalls: [],
  },
};

export const ASK_1_CARD: PdfCard = {
  format: "pdf",
  doc: "Stormwater fee waiver application.pdf",
  draft: 1 as DraftRev,
  filled: ASK_1_APPLIED.fields.map((f) => ({
    anchor: f.anchor,
    label: f.label,
    fullName: f.fullName,
    after: f.after,
    actor,
  })),
  ticked: [],
  computed: [{ anchor: a("frhb2y"), label: "7c. Total (add lines 7a and 7b)", after: "$1,840.00" }],
  notComputed: [
    {
      anchor: a("05vjqn"),
      label: "Waiver amount",
      why: "a script Acrobat runs when the form opens",
    },
  ],
  notes: [],
  pages: [],
  marksWaiting: 0,
  revisionsAdded: 1,
  write: "appended",
  signatures: [
    {
      sig: "71" as SigKey,
      signer: "Tolvey County Clerk (test)",
      state: "kept",
      stampRemoved: false,
    },
  ],
  secondLayer: "in_step",
  shownBy: { pdfium: 11, pdfjs: 11, of: 11 },
  notDone: [],
  notChecked: ["how Acrobat shows the form", "the signer's trust"],
};
