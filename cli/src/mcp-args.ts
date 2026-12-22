// The arguments of an MCP call as clients write them. A file's path is `path`; `file_path` and `file`, the names other
// file tools give it, are taken for it, and a name ao has not is named in the answer beside those it has.
import { z } from "zod";

export type CallArgs = Readonly<Record<string, unknown>>;
type Refused = { readonly refused: string };

const ALSO_PATH = ["file_path", "file"] as const;
const TAKES = {
  open: "path, and fresh, track or author if you choose",
  new: "path, and like, from, track or author if you choose",
  save: "path, and close, original, track or author if you choose",
  undo: "path",
  bring: "path and copies, the paths of the other copies, and only if you choose",
  look: "path, and out, sheet, pages, zoom, clean, range or near if you choose",
  find: "path and words",
  check: "path, and against or values if you choose",
  close: "path, and discard or original if you choose",
} as const;
export type FileVerb = keyof typeof TAKES;
export const isFileVerb = (name: string): name is FileVerb => Object.hasOwn(TAKES, name);

/** The call with its file under `path`, or why not: two names for it that say two files. */
export function withPath(verb: FileVerb, args: CallArgs): { readonly args: CallArgs } | Refused {
  let named = args;
  for (const also of ALSO_PATH) {
    const { [also]: file, ...rest } = named;
    if (file === undefined) continue;
    const { path = file } = rest;
    if (path !== file)
      return {
        refused: `ao: ${verb} works on one file, and path is ${JSON.stringify(path)} where ${also} is ${JSON.stringify(file)}: give path alone`,
      };
    named = { ...rest, path };
  }
  return { args: named };
}

/** The call's arguments as `schema` has them, or why not: each name the verb has not, each value it cannot take. */
export function taken<S extends z.ZodType>(
  verb: FileVerb,
  schema: S,
  args: CallArgs,
): { readonly data: z.infer<S> } | Refused {
  const read = z.safeParse(schema, args);
  if (read.success) return { data: read.data };
  const unknown = read.error.issues.flatMap((i) => (i.code === "unrecognized_keys" ? i.keys : []));
  const wrong = read.error.issues.map((i) => String(i.path[0])).filter((name) => args[name] !== undefined);
  const why = [
    ...(unknown.length > 0 ? [`has no ${unknown.join(" or ")}`] : []),
    ...(wrong.length > 0 ? [`cannot take ${[...new Set(wrong)].join(" or ")} as given`] : []),
  ];
  return { refused: `ao: ${verb} ${why.length > 0 ? `${why.join(" and ")}; it ` : ""}takes ${TAKES[verb]}` };
}
