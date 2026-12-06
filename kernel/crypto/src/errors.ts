// Every refusal kernel/crypto makes. A message names the rule and what to do, never a plaintext,
// an additional data value, or key material: these messages reach logs.

/** An input whose length or form does not parse. */
export type RefusalCode = "invalid-input";

export class CryptoRefusal extends Error {
  readonly code: RefusalCode;

  constructor(code: RefusalCode, message: string, options?: ErrorOptions) {
    super(message, options);
    this.name = "CryptoRefusal";
    this.code = code;
  }
}
