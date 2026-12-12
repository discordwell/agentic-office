// The PDF's turn-end checks, run by doc.check and at the turn's close over the draft the turn would save: the fill's
// six effect checks again on the final bytes, each failure reported under its check (structure as `package`, the
// named objects as `scope`, the readers and the drawings as `values`, the XFA nodes as `second_layer`); `signatures`,
// each signature intact at open still intact over the final bytes; `rights`, no family a signature or the file's /P
// forbids in the update; `round_trip`, a cold open reads every field as the draft holds it. A draft with no update
// writes nothing, so each check passes with nothing to say.
import type {
  CheckResult,
  FieldModel,
  PdfEffect,
  PdfEffectDiff,
  PdfStatement,
} from "@agentic-office/contracts";
import type { AnchorId, ObjRef } from "@agentic-office/types";
import {
  storedOf,
  storedText,
  verifyPdfEffect,
  type FillBase,
  type PdfReaders,
} from "../fill/index.ts";
import type { PdfModel } from "../read/index.ts";

export interface PdfTurnInput {
  readonly base: FillBase;
  /** The draft the turn would save, and the update it holds; effect null: no update. */
  readonly bytes: Uint8Array;
  readonly model: PdfModel;
  readonly effect: PdfEffect | null;
  readonly readers: PdfReaders;
  /** The final bytes opened cold, as a new session would read them; a string says why they did not open. */
  readonly cold: () => Promise<PdfModel | string>;
}
export interface TurnChecked {
  readonly results: readonly CheckResult[];
  readonly readBack: { readonly pdfium: number; readonly pdfjs: number; readonly of: number };
}

const result = (check: CheckResult["check"], statements: readonly PdfStatement[]): CheckResult => ({
  check,
  state: statements.length === 0 ? "pass" : "fail",
  statements,
});

/** The field an object belongs to: its own dictionary or one of its widgets'. */
function fieldOf(model: PdfModel, ref: ObjRef | null, effect: PdfEffect): AnchorId {
  const hit = (model.form?.fields ?? []).find(
    (f) => f.ref === ref || f.widgets.some((w) => w.ref === ref),
  );
  return hit?.anchor ?? effect.fields[0]?.anchor ?? ("000000" as AnchorId);
}

/** The first failure of the effect checks as the statement of its check. */
function diffStatement(
  d: PdfEffectDiff,
  model: PdfModel,
  effect: PdfEffect,
): [CheckResult["check"], PdfStatement] {
  const field = fieldOf(model, d.ref, effect);
  switch (d.check) {
    case "prefix":
      return [
        "package",
        { kind: "package.prefix_changed", at: Number(/byte (\d+)/u.exec(d.detail)?.[1] ?? 0) },
      ];
    case "xref":
      return [
        "package",
        { kind: "package.xref_broken", revision: model.revisions.length, detail: d.detail },
      ];
    case "named_objects":
      return d.ref === null
        ? [
            "package",
            { kind: "package.xref_broken", revision: model.revisions.length, detail: d.detail },
          ]
        : ["scope", { kind: "scope.object_outside_ops", ref: d.ref }];
    case "readers":
      return [
        "values",
        {
          kind: "values.reader_disagrees",
          field,
          reader: /PDF\.js/u.test(d.detail) ? "pdfjs" : "pdfium",
          read: d.detail,
          expected: "",
        },
      ];
    case "appearance":
      return ["values", { kind: "values.appearance_wrong", field, shows: d.detail, expected: "" }];
    case "second_layer":
      return [
        "second_layer",
        { kind: "second_layer.node_stale", field, node: "", holds: d.detail, expected: "" },
      ];
  }
}

// A usage rights signature an update takes out with the XFA layer (xfa_out) is gone by design, not broken.
function signatureStatements(base: PdfModel, now: PdfModel, effect: PdfEffect): PdfStatement[] {
  const after = new Map(now.signatures.map((s) => [s.key, s]));
  const out = effect.objects.some((o) => o.why === "xfa_out");
  return base.signatures.flatMap((s): PdfStatement[] =>
    s.digest === "intact" &&
    after.get(s.key)?.digest !== "intact" &&
    !(out && s.kind === "usage_rights")
      ? [{ kind: "signatures.digest_broken", sig: s.key, signer: s.signer }]
      : [],
  );
}

function rightsStatements(base: PdfModel, effect: PdfEffect): PdfStatement[] {
  const fill = base.rights.byFamily.fill;
  const fills = effect.objects.some(
    (o) => o.why === "fill" || o.why === "calculation" || o.why === "xfa_shared",
  );
  return fill.ok || !fills
    ? []
    : [{ kind: "rights.family_forbidden", family: "fill", by: fill.by, rule: fill.rule }];
}

const valueOf = (f: FieldModel): string => storedText(storedOf(f));

function roundTrip(model: PdfModel, cold: PdfModel | string): PdfStatement[] {
  if (typeof cold === "string")
    return [
      {
        kind: "round_trip.projection_differs",
        what: "page",
        anchor: null,
        page: 1,
        before: "the draft",
        after: cold,
      },
    ];
  const read = new Map((cold.form?.fields ?? []).map((f) => [f.anchor, f]));
  return (model.form?.fields ?? []).flatMap((f): PdfStatement[] => {
    const back = read.get(f.anchor);
    const after = back === undefined ? "(no such field)" : valueOf(back);
    return after === valueOf(f)
      ? []
      : [
          {
            kind: "round_trip.projection_differs",
            what: "field",
            anchor: f.anchor,
            page: null,
            before: valueOf(f),
            after,
          },
        ];
  });
}

export async function pdfTurnChecks(i: PdfTurnInput): Promise<TurnChecked> {
  const none = { pdfium: 0, pdfjs: 0, of: 0 };
  if (i.effect === null)
    return {
      results: (
        [
          "package",
          "scope",
          "signatures",
          "rights",
          "values",
          "second_layer",
          "round_trip",
        ] as const
      ).map((c) => result(c, [])),
      readBack: none,
    };
  const v = await verifyPdfEffect(i.base, i.bytes, i.effect, i.readers);
  const failed = v.diff === null ? null : diffStatement(v.diff, i.model, i.effect);
  const at = (check: CheckResult["check"]): PdfStatement[] =>
    failed !== null && failed[0] === check ? [failed[1]] : [];
  return {
    results: [
      result("package", at("package")),
      result("scope", at("scope")),
      result("signatures", signatureStatements(i.base.model, i.model, i.effect)),
      result("rights", rightsStatements(i.base.model, i.effect)),
      result("values", at("values")),
      result("second_layer", at("second_layer")),
      result("round_trip", roundTrip(i.model, await i.cold())),
    ],
    readBack: v.readBack,
  };
}
