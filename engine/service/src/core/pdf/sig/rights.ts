// What a file's signatures and its own permissions let a write do: one row per signature, one for an encrypted
// file's /P, and a family allowed only when every row that applies allows it. A lock's /P applies the certification
// row of the same P beside the lock's own row, so the strictest of DocMDP and a lock's /P wins.
import {
  OP_FAMILIES,
  type FormModel,
  type OpFamily,
  type PdfPermits,
  type Permit,
  type PermitRule,
  type Rights,
  type SignatureModel,
} from "@agentic-office/contracts";
import type { AnchorId, SigKey } from "@agentic-office/types";
import { keyOf, refOf, refParts, type ObjectDoc } from "../objects/index.ts";

type Row = Readonly<Record<OpFamily, Permit>>;

/** An encrypted file's /P, named by its encryption dictionary's object number. */
export interface FilePermissions {
  readonly by: SigKey;
  readonly permits: PdfPermits;
}

/** The permissions an encrypted file's author set; null for a file that is not encrypted. */
export function permissionsOf(doc: ObjectDoc): FilePermissions | null {
  if (doc.encryption === null) return null;
  const ref = refOf(keyOf(doc.trailer, "Encrypt"));
  return {
    by: String(ref === null ? 0 : refParts(ref).num) as SigKey,
    permits: doc.encryption.permits,
  };
}

/** ISO 32000-1 Table 22: filling needs bit 9 or bit 6, a note bit 6, a page change bit 11, a text change bit 4. */
function permissionsRow(p: FilePermissions): Row {
  const when = (ok: boolean): Permit => (ok ? yes() : { ok: false, by: p.by, rule: "permissions" });
  return {
    fill: when(p.permits.fill || p.permits.annotate),
    annotate: when(p.permits.annotate),
    pages: when(p.permits.assemble),
    text: when(p.permits.modify),
    redact: when(p.permits.modify),
  };
}

const APPROVAL_NOTE =
  "a strict validator such as pyHanko may still flag a note under an approval signature";
const COPY_UNSIGNED = "the redacted copy is a new file, unsigned";
const RIGHTS_LOST = "Adobe Reader loses the usage rights on the redacted copy";

const yes = (notice: string | null = null): Permit => ({ ok: true, notice });

function certificationRow(sig: SignatureModel, p: 1 | 2 | 3): Row {
  const no = (): Permit => ({ ok: false, by: sig.key, rule: `docmdp_${p}` as PermitRule });
  return {
    fill: p === 1 ? no() : yes(),
    annotate: p === 3 ? yes() : no(),
    pages: no(),
    text: no(),
    redact: yes(COPY_UNSIGNED),
  };
}

function approvalRow(sig: SignatureModel): Row {
  const no = (): Permit => ({ ok: false, by: sig.key, rule: "approval_policy" });
  return {
    fill: yes(),
    annotate: yes(APPROVAL_NOTE),
    pages: no(),
    text: no(),
    redact: yes(COPY_UNSIGNED),
  };
}

function usageRow(sig: SignatureModel): Row {
  const no = (): Permit => ({ ok: false, by: sig.key, rule: "usage_rights" });
  const usage = sig.usage ?? { form: [], annots: [], signature: [] };
  return {
    fill: usage.form.includes("FillIn") ? yes() : no(),
    annotate: usage.annots.includes("Create") ? yes() : no(),
    pages: no(),
    text: no(),
    redact: yes(RIGHTS_LOST),
  };
}

/** The rows one signature puts in force: its own, and the certification row of its lock's /P. */
export function rowsOf(sig: SignatureModel): Row[] {
  const own =
    sig.kind === "usage_rights"
      ? usageRow(sig)
      : sig.kind === "certification" && sig.docMdp !== null
        ? certificationRow(sig, sig.docMdp)
        : approvalRow(sig);
  const p = sig.lock?.p ?? null;
  return p === null ? [own] : [own, certificationRow(sig, p)];
}

/**
 * Which of two refusals a person hears: the file's own permissions, then a certification's, then a lock's, usage
 * rights' or an approval's.
 */
const STRICTNESS: readonly PermitRule[] = [
  "permissions",
  "docmdp_1",
  "docmdp_2",
  "docmdp_3",
  "field_lock",
  "usage_rights",
  "approval_policy",
];

function combine(permits: readonly Permit[]): Permit {
  const refusals = permits.filter((p): p is Permit & { ok: false } => !p.ok);
  if (refusals.length > 0)
    return refusals.reduce((a, b) =>
      STRICTNESS.indexOf(b.rule) < STRICTNESS.indexOf(a.rule) ? b : a,
    );
  const notices = [
    ...new Set(permits.map((p) => (p.ok ? p.notice : null)).filter((n) => n !== null)),
  ];
  return yes(notices.length === 0 ? null : notices.join("; "));
}

/** What one signature permits for one family: its rows combined. */
export const permitOf = (sig: SignatureModel, family: OpFamily): Permit =>
  combine(rowsOf(sig).map((row) => row[family]));

/** The fields a lock names: all, the listed ones and their kids, or all but those. */
function locked(lock: NonNullable<SignatureModel["lock"]>, form: FormModel): AnchorId[] {
  const named = (fullName: string): boolean =>
    lock.fields.some((f) => fullName === f || fullName.startsWith(`${f}.`));
  return form.fields
    .filter((f) => lock.action === "All" || (lock.action === "Include") === named(f.fullName))
    .map((f) => f.anchor);
}

/**
 * The strictest row across every signature and an encrypted file's own permissions, and the fields a FieldMDP lock
 * names. `permissions` is required so that no caller drops the /P row by leaving it out.
 */
export function rightsOf(model: {
  readonly signatures: readonly SignatureModel[];
  readonly form: FormModel | null;
  readonly permissions: FilePermissions | null;
}): Rights {
  const own = model.permissions;
  const rows = [
    ...model.signatures.flatMap(rowsOf),
    ...(own === null ? [] : [permissionsRow(own)]),
  ];
  const byFamily = Object.fromEntries(
    OP_FAMILIES.map((family) => [family, combine(rows.map((r) => r[family]))]),
  ) as Record<OpFamily, Permit>;
  const form = model.form;
  const lockedFields =
    form === null
      ? []
      : [
          ...new Set(
            model.signatures.flatMap((s) => (s.lock === null ? [] : locked(s.lock, form))),
          ),
        ];
  return { byFamily, lockedFields };
}
