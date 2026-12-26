// When the commands and tools of a session ran, by its record, what they showed, and what they wrote: what was written to a document at
// another time, somebody else wrote.
import { statSync } from "node:fs";
import { basename } from "node:path";
import { z } from "zod";
import { asJson, tailOf } from "./turn-end.ts";

/** Tools that write no document. */
const READS: ReadonlySet<string> = new Set(["Read", "Grep", "Glob", "LS", "WebFetch", "WebSearch", "TodoWrite", "AskUserQuestion", "ToolSearch", "Skill"]);
/** Tools whose work may go on after they answer. */
const GO_ON: ReadonlySet<string> = new Set(["Agent", "Task", "Workflow", "Monitor"]);
/** A command that leaves a process behind: "&" and no "&&", "2>&1" or "&>". */
const LEFT_RUNNING = /(?<![&>])&(?![&>\d])|\b(?:nohup|setsid|disown)\b/u;
/** The longest record that is read whole, in bytes: of a longer one nobody can tell what ran at its start. */
const WHOLE = 128 * 1024 * 1024;
/** What a disk may round a document's time by, in ms, where it keeps whole seconds alone. */
const ROUNDED = 2000;

const LineSchema = z.object({
  type: z.enum(["assistant", "user"]),
  timestamp: z.string(),
  message: z.object({ content: z.array(z.looseObject({ type: z.string() })) }),
});
const UseSchema = z.object({ type: z.literal("tool_use"), id: z.string(), name: z.string(), input: z.looseObject({ command: z.string().optional(), file_path: z.string().optional(), run_in_background: z.boolean().optional() }) });
const ResultSchema = z.object({ type: z.literal("tool_result"), tool_use_id: z.string() });
const ShownSchema = z.object({ type: z.literal("tool_result"), content: z.union([z.string(), z.array(z.looseObject({ text: z.string().optional() }))]) });

interface Ran {
  readonly name: string;
  readonly from: number;
  to: number;
  /** The one document it writes; null where nobody can tell. */
  readonly file: string | null;
}

/** The files that the tools of a session wrote by name, not those of a command, by its record at `path`; none where it tells of none. */
export function writtenBy(path: string): string[] {
  try {
    const uses = tailOf(path).split("\n").filter((l) => l.includes('"file_path"')).flatMap((l) => {
      const read = LineSchema.safeParse(asJson(l));
      return read.success ? read.data.message.content.map((part) => UseSchema.safeParse(part)) : [];
    });
    return [...new Set(uses.flatMap((u) => (u.success && !READS.has(u.data.name) && u.data.input.file_path !== undefined ? [u.data.input.file_path] : [])))];
  } catch {
    return [];
  }
}

/** What the tools of a session showed from a time on, in ms, by its record at `path`; "" where nothing can be read. */
export function shownIn(path: string, from: number): string {
  try {
    return tailOf(path).split("\n").filter((l) => l.includes('"tool_result"')).flatMap((l) => {
      const read = LineSchema.safeParse(asJson(l));
      if (!read.success || Date.parse(read.data.timestamp) < from) return [];
      return read.data.message.content.flatMap((part) => {
        const result = ShownSchema.safeParse(part);
        if (!result.success) return [];
        const { content } = result.data;
        return typeof content === "string" ? [content] : content.map((c) => c.text ?? "");
      });
    }).join("\n");
  } catch {
    return "";
  }
}

/** Whether something was written to a file at a time, in ms, by nothing of the session with its record at `path`: no tool of
 *  it ran then, or one command alone, which ao saw was not at it (`isInside`); false where the record does not tell. A
 *  person may type right after a tool or right before the next: no margin is left there. */
export function othersWrote(path: string): (file: string, ms: number, isInside?: boolean) => boolean {
  const ran = new Map<string, Ran>();
  try {
    if (statSync(path).size > WHOLE) return () => false;
    for (const line of tailOf(path, WHOLE).split("\n")) {
      if (!line.includes('"tool_')) continue;
      const read = LineSchema.safeParse(asJson(line));
      if (!read.success) continue;
      const at = Date.parse(read.data.timestamp);
      for (const part of read.data.message.content) {
        const [use, result] = [UseSchema.safeParse(part), ResultSchema.safeParse(part)];
        if (use.success && !READS.has(use.data.name)) {
          const { name, input } = use.data;
          ran.set(use.data.id, { name, from: at, to: Infinity, file: name === "Bash" ? null : (input.file_path ?? null) });
          if (input.run_in_background === true || LEFT_RUNNING.test(input.command ?? "") || GO_ON.has(name)) ran.set(`${use.data.id} on`, { name, from: at, to: Infinity, file: null });
        }
        const had = result.success ? ran.get(result.data.tool_use_id) : undefined;
        if (had !== undefined) had.to = at;
      }
    }
  } catch {
    return () => false;
  }
  return (file, ms, isInside = false) => {
    const margin = ms % 1000 === 0 ? ROUNDED : 0;
    const then = [...ran.values()].filter((r) => ms >= r.from - margin && ms <= r.to + margin && (r.file === null || basename(r.file) === basename(file)));
    return ran.size > 0 && (then.length === 0 || (isInside && then.length === 1 && then[0]?.name === "Bash"));
  };
}
