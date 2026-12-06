// doc.create through the session, one path for every format: the input repaired and parsed, the format and the name
// checked, the core's starter put through the create door, and the new file's draft opened, direct for the rest of
// the turn. Each format adds its first read: Word's here, a workbook's in sheet/create.ts, a deck's in
// deck/create.ts. A refusal writes nothing and opens nothing in the ledger: no document holds it.
import {
  CreateInputSchema,
  type CreateInput,
  WORD_CREATES,
  type CreateFormat,
  type CreateOutput,
  type RefusalReason,
  type Refused,
} from "@agentic-office/contracts";
import type { CallId } from "@agentic-office/types";
import { outline, project, RESULT_CHARS } from "../core/projection/index.ts";
import { docxStarter } from "../core/starters/docx.ts";
import { displayName } from "../core/styles/index.ts";
import { readDocument } from "../core/wml/index.ts";
import { viewContext } from "./docx/checks.ts";
import type { WordKernel } from "./docx/types.ts";
import { reopenOn, shut } from "./kernel/close.ts";
import { documents, draftOf } from "./kernel/docs.ts";
import { parseInput, type WireSchema } from "./kernel/input.ts";
import { refuse } from "./kernel/refuse.ts";
import { ledgerOf, type Draft, type KernelState, type Parts } from "./kernel/state.ts";

/** Every extension a name may end in. One that is not the asked format's is refused, never given another after it. */
const EXTENSIONS = [
  "docx",
  "docm",
  "dotx",
  "doc",
  "odt",
  "rtf",
  "txt",
  "md",
  "xlsx",
  "xlsm",
  "xls",
  "pptx",
  "pptm",
  "ppt",
  "pdf",
];
/** The example the invalid_input issue gives, per format. */
const EXAMPLE: Readonly<Record<CreateFormat, string>> = {
  docx: "Office move",
  xlsx: "Budget",
  pptx: "Board update",
};
/** Characters a file name on Windows, macOS or Linux cannot hold, the folder separators among them. */
const UNSAFE = /[<>:"/\\|?*\p{Cc}]/u;
const MAX_NAME = 200;

type Named =
  | { readonly ok: true; readonly name: string }
  | { readonly ok: false; readonly problem: string };

/** The name the file is stored under: as sent, with the format's extension added when it has none. */
function fileName(sent: string, format: CreateFormat): Named {
  const own = `.${format}`;
  const name = sent.trim();
  const lower = name.toLowerCase();
  if (name === "" || lower === own) return { ok: false, problem: "the name is empty" };
  if (/[/\\]/u.test(name)) return { ok: false, problem: "the name holds a folder" };
  if (UNSAFE.test(name))
    return { ok: false, problem: "the name holds a character a file name cannot hold" };
  if (name.length > MAX_NAME)
    return { ok: false, problem: `the name is ${name.length} characters, over ${MAX_NAME}` };
  if (lower.endsWith(own)) return { ok: true, name };
  const other = EXTENSIONS.find((e) => e !== format && lower.endsWith(`.${e}`));
  if (other !== undefined)
    return {
      ok: false,
      problem: `the name ends in ${name.slice(-other.length - 1)}, not ${own}`,
    };
  return { ok: true, name: `${name}${own}` };
}

/**
 * The shared part of doc.create: `serves` are the formats this session makes, `starter` the new file's bytes. Returns
 * the new file's draft, opened, or the refusal.
 */
/** A format's input schema and its starter, which takes the parsed input. */
export interface Starter<I extends CreateInput> {
  readonly schema: WireSchema<I>;
  readonly bytes: (input: I) => Uint8Array;
}

export async function makeFile<X extends Parts, I extends CreateInput>(
  s: KernelState<X>,
  raw: unknown,
  call: CallId,
  serves: readonly CreateFormat[],
  starter: Starter<I>,
): Promise<Draft<X> | Refused> {
  const original =
    typeof raw === "object" && raw !== null ? (raw as Readonly<Record<string, unknown>>) : {};
  const seq = ++s.seq;
  s.calls.set(call, { seq, tool: "doc.create", file: null, key: null });
  const no = (reason: RefusalReason): Promise<Refused> =>
    refuse(s, null, call, "doc.create", reason, original);
  const closed = shut(s);
  if (closed !== null) return no(closed);
  const parsed = parseInput("doc.create", starter.schema, raw);
  if (!parsed.ok) return no({ code: "invalid_input", issues: parsed.issues });
  const door = s.deps.create;
  const { format } = parsed.value;
  if (door === undefined || !serves.includes(format))
    return no({ code: "format_not_served", format, served: door === undefined ? [] : [...serves] });
  const named = fileName(parsed.value.name, format);
  if (!named.ok)
    return no({
      code: "invalid_input",
      issues: [
        {
          path: "name",
          problem: named.problem,
          expected: `a file name with no folder, such as "${EXAMPLE[format]}" or "${EXAMPLE[format]}.${format}"`,
          didYouMean: null,
        },
      ],
    });
  const key = named.name.toLowerCase();
  const taken = (await documents(s)).find((d) => d.name.toLowerCase() === key);
  if (taken !== undefined)
    return no({ code: "name_taken", name: taken.name, made: s.made.has(taken.file) });
  const made = await door.create({
    name: named.name,
    bytes: starter.bytes(parsed.value),
    actor: s.actor,
    provenance: { session: s.session, turn: s.turn, ref: call },
  });
  // Before the draft opens, so it opens direct, and the next call lists the new file.
  s.made.add(made.file);
  reopenOn(s, { outcome: "applied" });
  s.list = null;
  s.calls.set(call, { seq, tool: "doc.create", file: made.file, key: null });
  return draftOf(s, made.file, named.name);
}

export async function createOf(
  s: WordKernel,
  raw: unknown,
  call: CallId,
): Promise<CreateOutput | Refused> {
  const page = s.deps.policy.newPage ?? "letter";
  const doc = await makeFile(s, raw, call, WORD_CREATES, {
    schema: CreateInputSchema,
    bytes: () => docxStarter(page),
  });
  if ("outcome" in doc) return doc;
  const state = doc.state.doc;
  const view = viewContext(doc, s.deps.policy);
  const window = { scope: "body" as const, limit: 1, budgetChars: RESULT_CHARS };
  const empty = project(state, window, view).blocks[0]?.anchor;
  if (empty === undefined) throw new Error(`${doc.name}: the starter shows no paragraph`);
  doc.state = { ...doc.state, starter: empty };
  const { sheet } = readDocument(state.doc);
  const source = {
    type: "document" as const,
    file: doc.file,
    version: doc.baseVersion,
    anchor: empty,
  };
  return {
    doc: doc.name,
    file: doc.file,
    format: "docx",
    page,
    empty,
    styles: [...sheet.byId.values()].map((x) => displayName(sheet, x.id, x.id)),
    outline: { ...outline(state, view, ledgerOf(s, doc)), sources: [source] },
  };
}
