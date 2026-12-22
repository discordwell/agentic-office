// What a session's looks and saves have said of a file already, so that a fact that stays so is said once a session.
import { existsSync } from "node:fs";
import { join } from "node:path";
import { z } from "zod";
import { readJson, writeJson, type Paths } from "@agentic-office/host/state";
import { sessionOf } from "./page-drawer.ts";

/** What was named, and the session it was named in; null for a command run by hand. */
const NamedSchema = z.strictObject({ session: z.nullable(z.string()), named: z.array(z.string()) });

/** Of `names`, those the session has not named under `what` before; they are noted as named where the file has a folder. */
export function firstNamed(p: Paths, what: string, names: readonly string[], env: NodeJS.ProcessEnv): string[] {
  if (!existsSync(p.host)) return [...names];
  const kept = join(p.state, `${what}.json`);
  const session = sessionOf(env);
  const had = readJson(kept, NamedSchema);
  const named = had?.session === session ? had.named : [];
  const fresh = names.filter((n) => !named.includes(n));
  if (fresh.length > 0) writeJson(kept, { session, named: [...named, ...fresh] });
  return fresh;
}
