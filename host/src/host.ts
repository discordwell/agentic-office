// The process's host: for the command line it is the disk itself. The file on disk is its own head, the side store
// is a file of the state folder, LibreOffice is the one $SOFFICE or the PATH names, and the author is --author or
// ao's own.
import type { AoHost } from "@agentic-office/runtime/ao";
import type { ToolActor } from "@agentic-office/ids";
import { DiskSidecarStore } from "./sidecar.ts";
import { programOf } from "./programs.ts";
import { sofficeOf, sofficeTransport } from "./soffice.ts";
import { pathsOf } from "./state.ts";

/** The name the agent's tracked changes carry when no --author names one: Word needs one on each. */
export const AO_AUTHOR = "Agent";
/**
 * The author Word itself gives every comment of a file whose personal information is taken out, which stands for
 * nobody: a new comment's in a direct save with no --author, which leaves no other name of ao's in the file.
 */
export const NOBODY = "Author";

export const diskHost: AoHost = {
  ready: () => Promise.resolve(),
  made: () => Promise.resolve(null),
  noConverter: () =>
    process.platform === "darwin"
      ? "no renderer found (no soffice on the PATH or in LibreOffice.app, and SOFFICE is not set)"
      : "no renderer found (no soffice on the PATH, and SOFFICE is not set)",
  // The author a command names is a person, whose name is theirs as it was typed; ao's own is the agent's.
  actor: (asked): ToolActor => ({
    principal: "local",
    kind: asked === AO_AUTHOR ? "agent" : "person",
    author: asked,
  }),
  store: () => null,
  sidecar: (path) => new DiskSidecarStore(pathsOf(path)),
  converter(env, limit) {
    const soffice = sofficeOf(env);
    return soffice === null ? null : sofficeTransport(soffice, limit);
  },
  program: (path, env) => programOf(path, env),
  // A file on disk is its own head: no store keeps a copy of it.
  twin: () => Promise.resolve(null),
  // A file on disk has no session whose sources a marker could name: a marker is the line's own text.
  citations: () => null,
  done: () => undefined,
};

let current: AoHost = diskHost;

/** The host every command of this process runs over from now on. */
export function useHost(host: AoHost): void {
  current = host;
}

export const aoHost = (): AoHost => current;
