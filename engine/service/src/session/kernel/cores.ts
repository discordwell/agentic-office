// Which of the kernel's cores serves a document or a call: a session that holds a Word file and a deck holds one core
// per format, and a document's format is read from its name, as the door lists it. A kernel of one core serves every
// document with it, whatever its name.
import type { DocFormat, InputIssue } from "@agentic-office/contracts";
import type { CoreOf, KernelState, Parts } from "./state.ts";

const FORMATS: Readonly<Record<string, DocFormat>> = {
  docx: "docx",
  docm: "docx",
  dotx: "docx",
  dotm: "docx",
  xlsx: "xlsx",
  xlsm: "xlsx",
  pptx: "pptx",
  pptm: "pptx",
  ppsx: "pptx",
  potx: "pptx",
  pdf: "pdf",
};

/** "Budget.xlsx" is a workbook; a name with no known extension is null. */
export function formatOfName(name: string): DocFormat | null {
  const ext = /\.([A-Za-z]+)$/u.exec(name.trim())?.[1]?.toLowerCase() ?? "";
  return FORMATS[ext] ?? null;
}

/** A picture or media file of the session: an attachment no core opens. */
const ATTACHMENT = /\.(png|jpe?g|gif|svg|bmp|tiff?|emf|wmf|mp4|mov|mp3|wav)$/iu;

/** Whether a file is a document this kernel serves: of a format one of its cores opens, or of no known kind. */
export function served<X extends Parts>(s: KernelState<X>, name: string): boolean {
  if (ATTACHMENT.test(name.trim())) return false;
  const format = formatOfName(name);
  return format === null || s.cores.some((c) => c.format === format);
}

/** A call's `doc` that names a file of the session no core opens: what it is, and the documents to name instead. */
export function notServedIssue<X extends Parts>(
  s: KernelState<X>,
  name: string,
  documents: readonly string[],
): InputIssue {
  const listed = documents.map((d) => `"${d}"`).join(", ");
  const picture = ATTACHMENT.test(name.trim());
  const takes = picture && s.cores.some((c) => c.format === "pptx");
  return {
    path: "doc",
    problem: `"${name}" is ${picture ? "a picture" : "a file"} of the session, not a document${takes ? "; deck.picture takes it as image" : " a tool here opens"}`,
    expected: documents.length === 0 ? "a document of the session" : `one of ${listed}`,
    didYouMean: documents.length === 1 ? (documents[0] ?? null) : null,
  };
}

const first = <X extends Parts>(s: KernelState<X>): CoreOf<X> => {
  const c = s.cores[0];
  if (c === undefined) throw new Error("a kernel with no core");
  return c;
};

/** The core of a document by its name. */
export function coreForName<X extends Parts>(s: KernelState<X>, name: string): CoreOf<X> {
  if (s.cores.length === 1) return first(s);
  const format = formatOfName(name);
  return s.cores.find((c) => c.format === format) ?? first(s);
}

/** The core a tool belongs to when no document says: the one core whose writes hold it, else the first. */
export function coreForTool<X extends Parts>(s: KernelState<X>, tool: string): CoreOf<X> {
  const serving = s.cores.filter((c) => c.writes.includes(tool));
  return serving.length === 1 ? (serving[0] ?? first(s)) : first(s);
}

/** The format of the one core whose writes hold a tool; undefined for a tool several formats serve. */
export function kindOfTool<X extends Parts>(
  s: KernelState<X>,
  tool: string,
): DocFormat | undefined {
  const serving = s.cores.filter((c) => c.writes.includes(tool));
  return serving.length === 1 ? serving[0]?.format : undefined;
}

/** The end-of-turn check's lines of every core, once each. */
export function coversOf<X extends Parts>(
  s: KernelState<X>,
): { readonly checked: readonly string[]; readonly notChecked: readonly string[] } {
  return {
    checked: [...new Set(s.cores.flatMap((c) => c.covers.checked))],
    notChecked: [...new Set(s.cores.flatMap((c) => c.covers.notChecked))],
  };
}
