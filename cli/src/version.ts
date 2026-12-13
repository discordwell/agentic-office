// The release's version, as package.json names it (scripts/release.sh holds plugin.json to the same): ao --version
// prints it, and the MCP server names it.
import pkg from "../../package.json" with { type: "json" };

export const AO_VERSION: string = pkg.version;
