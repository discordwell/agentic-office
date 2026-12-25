// The ao program: `ao open|save|look <file.docx>`, and `ao mcp`. The bundle and the single executable start here, with
// little code of its own: a client asks a server that has just started for its tools and goes on without them when they
// are slow, and reading the formats' code takes most of a start. So the server answers first (mcp-serve.ts), and the
// work, a bundle of its own, is loaded after that, or at once for a command.
import { ahead, commandTold, isTold } from "./ahead.ts";
import { serveAo } from "./mcp-serve.ts";
import { standing } from "./shell-folder.ts";

const work = (): Promise<typeof import("./work.ts")> => import("./work.ts");

const given = process.argv.slice(2);
if (isTold(process.env)) {
  const { runCommand } = await work();
  const told = await commandTold();
  if (told !== null) await runCommand(told);
} else if (given.length === 1 && given[0] === "mcp") {
  standing(given, [], process.env);
  await serveAo(async () => (await work()).served(process.env));
} else {
  const check = ahead(given, process.env);
  await (await work()).runCommand(given, check);
}
