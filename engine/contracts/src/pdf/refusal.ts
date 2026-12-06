// The PDF's 31 refusal reasons, which join RefusalReason in refusal.ts; the schemas are in refusal-schema.ts. A
// code is new where an existing member's payload names cells, slides or blocks; the PDF reuses Word's and the
// workbook's codes where the payload fits unchanged. A signature is never routed around.
import type { CorrectedCall } from "@agentic-office/tools";
import type { AnchorId, DraftRev, Rect, SigKey } from "@agentic-office/types";
import type { NoteKind, SignatureKind } from "./model-facts.ts";
import type { ChoiceOption, PdfTextKind } from "./model-values.ts";
import type { OpFamily, PermitRule } from "./rights.ts";

/** How the view names a field: its printed label under fb, its full name under plain, filled by the core. */
type Label = string | null;
export type PdfRefusal =
  | {
      readonly code: "page_not_found";
      readonly given: string;
      readonly pages: number;
      readonly didYouMean: string | null;
    }
  | {
      /** Every reading is a whole call under "send one of:". */
      readonly code: "page_shifted";
      readonly page: number;
      readonly base: DraftRev;
      readonly current: DraftRev;
      readonly readings: readonly {
        readonly page: number;
        readonly firstLine: string;
        readonly call: CorrectedCall;
      }[];
    }
  | {
      readonly code: "field_not_found";
      readonly given: string;
      readonly closest: readonly {
        readonly anchor: AnchorId;
        readonly label: Label;
        readonly name: string;
      }[];
    }
  /** pdf-label (T1). */
  | {
      readonly code: "field_label_not_found";
      readonly label: string;
      readonly closest: readonly { readonly anchor: AnchorId; readonly label: string }[];
    }
  | {
      readonly code: "field_label_ambiguous";
      readonly label: string;
      readonly matches: readonly {
        readonly anchor: AnchorId;
        readonly label: string;
        readonly section: string | null;
        readonly page: number;
      }[];
    }
  | {
      /** holders: the fields that hold `expect`; exactly one gives the corrected call at it. */
      readonly code: "field_value_mismatch";
      readonly target: string;
      readonly label: Label;
      readonly expect: string;
      readonly now: string;
      readonly holders: readonly { readonly anchor: AnchorId; readonly label: Label }[];
    }
  | {
      readonly code: "expect_needed";
      readonly field: AnchorId;
      readonly label: Label;
      readonly now: string;
    }
  | {
      readonly code: "value_not_a_choice";
      readonly field: AnchorId;
      readonly label: Label;
      readonly sent: string;
      readonly choices: readonly ChoiceOption[];
    }
  | {
      /** Two readings print as whole calls under "send one of:"; none gives an example. */
      readonly code: "value_format";
      readonly field: AnchorId;
      readonly label: Label;
      readonly format: string;
      readonly sent: string;
      readonly readings: readonly CorrectedCall[];
      readonly example: string;
    }
  | {
      readonly code: "value_too_long";
      readonly field: AnchorId;
      readonly label: Label;
      readonly max: number;
      readonly got: number;
    }
  | {
      readonly code: "font_lacks_characters";
      readonly target: string;
      readonly label: Label;
      readonly font: string;
      readonly chars: readonly string[];
      /** The value as sent, which the chars are in. */
      readonly sent: string;
    }
  | {
      readonly code: "read_only_field";
      readonly field: AnchorId;
      readonly label: Label;
      readonly why: "flag" | "signature" | "button" | "rich_text" | "password" | "file_select";
    }
  | {
      /** from: the fields to fill instead, or "script" for a field a script computes. */
      readonly code: "calculated_field";
      readonly field: AnchorId;
      readonly label: Label;
      readonly from: readonly AnchorId[] | "script";
    }
  | {
      readonly code: "field_locked";
      readonly field: AnchorId;
      readonly by: SigKey;
      readonly signer: string | null;
    }
  | { readonly code: "xfa_unbound"; readonly fields: readonly AnchorId[]; readonly why: string }
  | {
      readonly code: "readers_disagree";
      readonly field: AnchorId;
      readonly pdfium: string;
      readonly objects: string;
    }
  | {
      /** What the signature still allows; no refusal offers a route around it. */
      readonly code: "signature_forbids";
      readonly family: OpFamily;
      readonly by: SigKey;
      /** permissions: no signature, the file's own /P, which its encryption dictionary `by` holds. */
      readonly kind: SignatureKind | "permissions";
      readonly signer: string | null;
      readonly rule: PermitRule;
      readonly allows: readonly OpFamily[];
    }
  | {
      readonly code: "file_read_only";
      readonly why: "portfolio" | "xfa_dynamic" | "repaired_signed";
    }
  | {
      /** differs: the character of the closest line that differs. */
      readonly code: "quote_not_found";
      readonly quote: string;
      readonly page: number | null;
      readonly closest: readonly {
        readonly page: number;
        readonly line: string;
        readonly differs: string;
      }[];
      readonly onPages: readonly number[];
    }
  | {
      readonly code: "quote_ambiguous";
      readonly quote: string;
      readonly matches: readonly {
        readonly page: number;
        readonly block: AnchorId;
        readonly occurrence: number;
        readonly context: string;
      }[];
    }
  | { readonly code: "no_text_layer"; readonly page: number; readonly kind: PdfTextKind }
  | {
      /** A PDF/A rule forbids the change: `rule` names it. */
      readonly code: "pdfa_forbids";
      readonly part: string;
      readonly what: "transparency" | "untagged_note";
      readonly rule: string;
    }
  | { readonly code: "not_a_note"; readonly note: AnchorId; readonly kind: NoteKind }
  | {
      /** A change to another author's text is refused: `reply` adds a note of ours in its place instead. */
      readonly code: "foreign_note";
      readonly note: AnchorId;
      readonly author: string | null;
      readonly reply: CorrectedCall;
    }
  | {
      readonly code: "field_names_collide";
      readonly names: readonly string[];
      readonly withPrefix: CorrectedCall;
    }
  | { readonly code: "last_page" }
  | {
      readonly code: "links_would_break";
      readonly pages: readonly number[];
      readonly holders: readonly {
        readonly kind: "bookmark" | "link" | "destination";
        readonly what: string;
        readonly anchor: AnchorId | null;
      }[];
    }
  | {
      readonly code: "area_outside_page";
      readonly page: number;
      readonly rect: Rect;
      readonly crop: Rect;
    }
  | {
      /** room: the old width plus the space before the next text, less 0.5 pt. Never proposes words. */
      readonly code: "text_does_not_fit";
      readonly quote: string;
      readonly font: string;
      readonly size: number;
      readonly oldWidth: number;
      readonly newWidth: number;
      readonly room: number;
    }
  | { readonly code: "font_forbids_edit"; readonly font: string; readonly fsType: number }
  | {
      readonly code: "text_not_editable";
      readonly quote: string;
      readonly why:
        | "type3"
        | "vertical"
        | "shared_xobject"
        | "actual_text"
        | "invisible"
        | "several_lines"
        | "several_fonts"
        | "geometry_unsure";
    };
