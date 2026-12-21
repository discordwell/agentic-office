// The one conversion a drawing makes, through the host's converter (render/convert.ts's client over soffice or a
// converter service), and the refusals a drawing can end in, each with LibreOffice's or the converter's reason.
import type { ConvertTarget, OfficeConverter } from "@agentic-office/contracts/render";

/**
 * Why a file was not drawn: nothing is made of it. asked: the settings name what the file does not hold, or
 * leave out all of it, and the detail says what to ask for instead.
 */
export interface DrawRefused {
  readonly ok: false;
  readonly why: "unreadable" | "no_pages" | "refused" | "late" | "asked";
  readonly detail: string;
}

export type Drew<F> = { readonly ok: true; readonly pdf: Uint8Array; readonly facts: F } | DrawRefused;

export async function converted(
  converter: OfficeConverter,
  source: { readonly name: string; readonly bytes: Uint8Array },
  target: ConvertTarget,
  deadlineMs: number,
): Promise<{ readonly ok: true; readonly pdf: Uint8Array } | DrawRefused> {
  const r = await converter.convert(source, target, deadlineMs);
  if (r.ok) return { ok: true, pdf: r.pdf };
  const { code, detail } = r.refusal;
  if (code === "deadline") return { ok: false, why: "late", detail };
  if (code === "load_failed")
    return { ok: false, why: "refused", detail: "LibreOffice could not load it" };
  return { ok: false, why: "refused", detail: `${code.replaceAll("_", " ")}: ${detail}` };
}
