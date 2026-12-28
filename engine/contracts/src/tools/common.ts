// Fields every document manifest shares.
import { defineTool, type Schema, type ToolManifest } from "@agentic-office/tools";

/**
 * A tool as the engine's table holds it: the name, the input and the output of one of a session's doors. No model reads
 * it, so it carries no text, and no command, skill or registration serves it: ao's folder is what the agent reads for
 * every format.
 */
export function engineTool<I, O>(t: {
  readonly name: `${"doc" | "deck" | "pdf" | "sheet"}.${string}`;
  readonly input: Schema<I>;
  readonly output: Schema<O>;
  readonly risk: "read" | "write";
  readonly returnsFacts: boolean;
}): ToolManifest<I, O> {
  const [group, verb] = t.name.split(".") as [string, string];
  return defineTool<I, O>({
    name: t.name,
    wireName: `${group}_${verb}`,
    cli: { group: "doc", command: verb },
    description: "",
    input: t.input,
    output: t.output,
    risk: t.risk,
    egress: "none",
    returnsFacts: t.returnsFacts,
    owner: "office",
    test: "",
    evalFixture: "",
  });
}
