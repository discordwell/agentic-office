// The PDF model's value types that a contracts file names, so no contracts file names a service type. The model
// itself (PdfModel, PageModel, TextLine, TextBlock) is the service's, in core/pdf/read/model.ts. Signatures, notes,
// encryption and the file's other facts are in model-facts.ts.
import { z } from "zod";
import { brandedString, type Schema } from "@agentic-office/tools";
import type { AnchorId, ObjRef, PageKey, PdfBox, Rect, SigKey } from "@agentic-office/types";

/** What a page carries as text. Word's BlockKind (types/src/anchor.ts) is a different set. */
export type PdfTextKind = "real" | "scanned" | "ocr_layer" | "mixed" | "none";
export type PdfBlockKind =
  | "heading"
  | "paragraph"
  | "list_item"
  | "table"
  | "caption"
  | "header"
  | "footer"
  | "page_number"
  | "form_area"
  | "other";

export interface FormModel {
  readonly fields: readonly FieldModel[];
  readonly sections: readonly FormSection[];
  /** /CO */
  readonly calcOrder: readonly AnchorId[];
  readonly xfa: XfaLayer;
  /** Read, never written. */
  readonly needAppearances: boolean;
}
export interface FormSection {
  readonly title: string;
  readonly page: number;
  readonly fields: readonly AnchorId[];
  readonly from: "tag" | "heading" | "box";
}
export type FieldKind =
  | "text"
  | "checkbox"
  | "radio"
  | "combo"
  | "list"
  | "push_button"
  | "signature";
export interface FieldFlags {
  readonly readOnly: boolean;
  readonly required: boolean;
  readonly noExport: boolean;
  readonly multiline: boolean;
  readonly comb: boolean;
  readonly password: boolean;
  readonly fileSelect: boolean;
  readonly richText: boolean;
  readonly editable: boolean;
  readonly multiSelect: boolean;
  readonly noToggleToOff: boolean;
  readonly radiosInUnison: boolean;
}
/** Arithmetic over fields' numbers, as a form's script states it (an XFA calculate). */
export type CalcExpr =
  | { readonly t: "num"; readonly v: number }
  | { readonly t: "ref"; readonly a: AnchorId }
  | {
      readonly t: "op";
      readonly op: "+" | "-" | "*" | "/";
      readonly l: CalcExpr;
      readonly r: CalcExpr;
    }
  | { readonly t: "neg"; readonly e: CalcExpr };
/**
 * How a field is computed. `mentions`: names found in a script's text, a guess. `expression`: a script that is plain
 * arithmetic, which the core computes; `decimals`, the places the form stores its result with, or null for as many as
 * it has.
 */
export type FieldCalc =
  | {
      readonly kind: "simple";
      readonly fn: "SUM" | "PRD" | "AVG" | "MIN" | "MAX";
      readonly of: readonly AnchorId[];
    }
  | {
      readonly kind: "expression";
      readonly expr: CalcExpr;
      readonly of: readonly AnchorId[];
      readonly decimals: number | null;
    }
  | { readonly kind: "script"; readonly mentions: readonly AnchorId[] };
/** Where a field's value lives in the XFA data. `shared`: the other fields bound to the node, written with it. */
export type XfaNode =
  | { readonly kind: "none" }
  | { readonly kind: "unresolved"; readonly why: string }
  | {
      readonly kind: "bound";
      readonly path: string;
      readonly rule: "normal" | "global" | "data_ref";
      readonly shared: readonly AnchorId[];
      /** false: the data has no node yet, and the first fill creates it. */
      readonly exists: boolean;
    };
export interface FieldModel {
  readonly anchor: AnchorId;
  readonly ref: ObjRef;
  /** Partial names joined by ".". */
  readonly fullName: string;
  readonly kind: FieldKind;
  readonly value: FieldValue;
  readonly defaultValue: FieldValue | null;
  readonly flags: FieldFlags;
  readonly maxLen: number | null;
  /** combo and list: /Opt; radio: each widget's on-state with the words printed beside it; checkbox: its on-state. */
  readonly choices: readonly ChoiceOption[];
  readonly format: FieldFormat | null;
  readonly calc: FieldCalc | null;
  readonly label: FieldLabel;
  /** /TU as stored. */
  readonly tooltip: string | null;
  readonly widgets: readonly WidgetModel[];
  /** FieldMDP locks that name this field. */
  readonly lockedBy: readonly SigKey[];
  readonly xfaNode: XfaNode;
  /** PDFium's form layer and the object tree gave the same kind and value at open. */
  readonly readersAgree: boolean;
}
export interface ChoiceOption {
  readonly export: string;
  readonly shown: string;
}
/** A state is stored as its name with the slash: "/1", "/Yes". */
export type FieldValue =
  | { readonly v: "empty" }
  | { readonly v: "text"; readonly text: string }
  | { readonly v: "state"; readonly on: boolean; readonly state: string }
  | { readonly v: "chosen"; readonly exports: readonly string[] }
  | { readonly v: "signed"; readonly by: SigKey };
/** A widget's look as its /DA, /MK and /Q give it. size 0: auto. */
export interface WidgetLook {
  readonly da: string | null;
  readonly font: ObjRef | null;
  readonly fontName: string;
  readonly size: number;
  readonly color: string;
  readonly quadding: 0 | 1 | 2;
  readonly rotate: 0 | 90 | 180 | 270;
  readonly border: string | null;
  readonly fill: string | null;
}
export interface WidgetModel {
  readonly ref: ObjRef;
  readonly page: PageKey;
  readonly box: PdfBox;
  readonly rect: Rect;
  readonly visible: "yes" | "hidden_flag" | "no_area" | "off_page";
  readonly onState: string | null;
  readonly appearance: "present" | "missing";
  readonly look: WidgetLook;
}
/** Read from the field's /AA /F and /K actions by function name and arguments only; JavaScript is never run. */
export type FieldFormat =
  | {
      readonly f: "number";
      readonly decimals: number;
      readonly separators: 0 | 1 | 2 | 3 | 4;
      readonly currency: string | null;
      /** The currency sign follows the number: AFNumber_Format's bCurrencyPrepend is false. */
      readonly currencyAfter?: boolean;
      /** negStyle 0 to 3: a minus, the number in red with no minus, parentheses, parentheses in red. */
      readonly negative: "minus" | "parens" | "red" | "red_parens";
    }
  | { readonly f: "percent"; readonly decimals: number; readonly separators?: 0 | 1 | 2 | 3 | 4 }
  | { readonly f: "date"; readonly pattern: string }
  | { readonly f: "time"; readonly pattern: string }
  /** AFSpecial_Format 0 to 3. */
  | { readonly f: "zip" | "zip4" | "phone" | "ssn" }
  /** AFSpecial_KeystrokeEx("99-999-9999"). */
  | { readonly f: "mask"; readonly mask: string }
  /** Any other format or keystroke script: shown, not checked. */
  | { readonly f: "script" };
/** The words a person reads by a field, and where the label finder found them. */
export interface FieldLabel {
  readonly text: string | null;
  readonly source:
    | "tag"
    | "left"
    | "right"
    | "above"
    | "cell"
    | "grid"
    | "below"
    | "tooltip"
    | "name";
  /** false: two candidates within 10% of each other's distance, or the winner past half its limit. */
  readonly sure: boolean;
  /** The tooltip, when it holds words the printed label lacks; at most 80 characters, the whole text through pdf.find. */
  readonly alsoTooltip: string | null;
  /** Text printed inside the widget's box, such as "mm/dd/yyyy". */
  readonly hint: string | null;
}
export type XfaLayer =
  | { readonly kind: "none" }
  | { readonly kind: "dynamic" }
  | {
      readonly kind: "hybrid";
      readonly datasets: ObjRef;
      readonly template: ObjRef;
      readonly bound: number;
      readonly sharedNodes: number;
      readonly missingNodes: number;
      readonly unresolved: readonly AnchorId[];
    };

export const SigKeySchema: Schema<SigKey> = brandedString<SigKey>(/^(?:\d+|ur3)$/);
export const RectSchema: Schema<Rect> = z.strictObject({
  x0: z.number(),
  top: z.number(),
  x1: z.number(),
  bottom: z.number(),
});
export const PdfTextKindSchema: Schema<PdfTextKind> = z.enum([
  "real",
  "scanned",
  "ocr_layer",
  "mixed",
  "none",
]);
export const PdfBlockKindSchema: Schema<PdfBlockKind> = z.enum([
  "heading",
  "paragraph",
  "list_item",
  "table",
  "caption",
  "header",
  "footer",
  "page_number",
  "form_area",
  "other",
]);
export const FieldKindSchema: Schema<FieldKind> = z.enum([
  "text",
  "checkbox",
  "radio",
  "combo",
  "list",
  "push_button",
  "signature",
]);
export const ChoiceOptionSchema: Schema<ChoiceOption> = z.strictObject({
  export: z.string(),
  shown: z.string(),
});
export const FieldLabelSchema: Schema<FieldLabel> = z.strictObject({
  text: z.nullable(z.string()),
  source: z.enum(["tag", "left", "right", "above", "cell", "grid", "below", "tooltip", "name"]),
  sure: z.boolean(),
  alsoTooltip: z.nullable(z.string().max(80)),
  hint: z.nullable(z.string()),
});
