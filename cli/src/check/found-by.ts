// How the command runs the rules of a check. It is apart from the names of a check's parts (parts.ts), which `ao mcp` has
// before it loads any code that reads a file.
import type { Finding } from "@agentic-office/service/ao/check";
import { foundBy as ruled, type Finder } from "@agentic-office/service/ao/found";

/** What the rules say, in their order. One that fails says so on standard error, and the others go on. */
export const foundBy = <L>(finders: readonly Finder<L>[], at: L): Promise<Finding[]> =>
  ruled(finders, at, (rule, error) => console.error(`ao check: ${rule} failed: ${String(error)}`));
