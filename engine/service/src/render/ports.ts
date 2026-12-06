// The port the converter sends through. The host supplies it: sofficeTransport (host/src/soffice.ts) answers it with
// a local LibreOffice, and a host may supply one over HTTP to a converter service instead.

/** One field of the multipart form a conversion posts: a text value, or the file. */
export type FormField =
  | { readonly name: string; readonly value: string }
  | {
      readonly name: string;
      readonly file: { readonly bytes: Uint8Array; readonly name: string };
    };

/**
 * What one request got, never a throw. An answer is its status, its Content-Type and its body. `timedOut` is no
 * answer before the deadline; `unreachable` is a request that reached no server, as a refused address or a refused
 * connection.
 */
export type TransportAnswer =
  | { readonly status: number; readonly contentType: string | null; readonly bytes: Uint8Array }
  | { readonly timedOut: true }
  | { readonly unreachable: true };

export interface ConvertRequest {
  /** The converter's path for the format asked (convert.ts ROUTE). */
  readonly path: string;
  /** In order: the file first. */
  readonly form: readonly FormField[];
  /** The whole request, body included. */
  readonly deadlineMs: number;
}

export interface ConvertTransport {
  send(request: ConvertRequest): Promise<TransportAnswer>;
}
