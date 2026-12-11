/**
 * Deterministic id generation. Every id the fake mints (events, messages,
 * tokens, subjects, tenants) comes from here, so a run with the same seed and
 * the same request sequence produces the same ids, and a restored snapshot
 * continues the sequence where it left off.
 *
 * Each draw is derived from (seed, namespace, per-namespace counter) through a
 * 128-bit string hash feeding a small PRNG. Pure JS: no `node:crypto`, so the
 * core stays runtime-neutral. Not cryptographic; the fake's tokens are only
 * valid against the fake.
 */

export const ALPHABETS = {
  /** Lowercase base32hex, the alphabet of Google Calendar event ids. */
  base32hex: "0123456789abcdefghijklmnopqrstuv",
  hex: "0123456789abcdef",
  digits: "0123456789",
  alphanumeric: "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz",
  base64url: "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789-_",
} as const;

export interface TokenOptions {
  /** Length of the random part. Default 26. */
  length?: number;
  /** Characters to draw from. Default `ALPHABETS.base32hex`. */
  alphabet?: string;
  /** Fixed text put in front of the random part. */
  prefix?: string;
}

export interface IdGeneratorState {
  seed: string;
  counters: Record<string, number>;
}

/** cyrb128: a 128-bit non-cryptographic string hash (four 32-bit words). */
function cyrb128(str: string): [number, number, number, number] {
  let h1 = 1779033703;
  let h2 = 3144134277;
  let h3 = 1013904242;
  let h4 = 2773480762;
  for (let i = 0; i < str.length; i++) {
    const k = str.charCodeAt(i);
    h1 = h2 ^ Math.imul(h1 ^ k, 597399067);
    h2 = h3 ^ Math.imul(h2 ^ k, 2869860233);
    h3 = h4 ^ Math.imul(h3 ^ k, 951274213);
    h4 = h1 ^ Math.imul(h4 ^ k, 2716044179);
  }
  h1 = Math.imul(h3 ^ (h1 >>> 18), 597399067);
  h2 = Math.imul(h4 ^ (h2 >>> 22), 2869860233);
  h3 = Math.imul(h1 ^ (h3 >>> 17), 951274213);
  h4 = Math.imul(h2 ^ (h4 >>> 19), 2716044179);
  h1 ^= h2 ^ h3 ^ h4;
  h2 ^= h1;
  h3 ^= h1;
  h4 ^= h1;
  return [h1 >>> 0, h2 >>> 0, h3 >>> 0, h4 >>> 0];
}

/** sfc32: a small fast PRNG with 128 bits of state, returning uint32s. */
function sfc32(seed: [number, number, number, number]): () => number {
  let [a, b, c, d] = seed;
  const next = (): number => {
    a >>>= 0;
    b >>>= 0;
    c >>>= 0;
    d >>>= 0;
    let t = (a + b) | 0;
    a = b ^ (b >>> 9);
    b = (c + (c << 3)) | 0;
    c = (c << 21) | (c >>> 11);
    d = (d + 1) | 0;
    t = (t + d) | 0;
    c = (c + t) | 0;
    return t >>> 0;
  };
  for (let i = 0; i < 12; i++) next(); // warm up away from the raw hash
  return next;
}

export class IdGenerator {
  #seed: string;
  #counters = new Map<string, number>();

  constructor(seed: string) {
    this.#seed = seed;
  }

  static fromJSON(state: IdGeneratorState): IdGenerator {
    const ids = new IdGenerator(state.seed);
    ids.load(state);
    return ids;
  }

  /** Replaces this generator's seed and counters with `state`, in place. */
  load(state: IdGeneratorState): void {
    this.#seed = state.seed;
    this.#counters = new Map(Object.entries(state.counters));
  }

  get seed(): string {
    return this.#seed;
  }

  /** The next integer in `namespace`, starting at 1. */
  next(namespace: string): number {
    const n = (this.#counters.get(namespace) ?? 0) + 1;
    this.#counters.set(namespace, n);
    return n;
  }

  /** A deterministic random-looking token, unique in practice per namespace. */
  token(namespace: string, options: TokenOptions = {}): string {
    const length = options.length ?? 26;
    const alphabet = options.alphabet ?? ALPHABETS.base32hex;
    if (alphabet.length === 0) throw new Error("token alphabet is empty");
    if (!Number.isInteger(length) || length <= 0) {
      throw new Error(`token length must be a positive integer, got ${length}`);
    }
    const rand = this.#stream(namespace);
    let out = "";
    for (let i = 0; i < length; i++) out += alphabet[rand() % alphabet.length];
    return (options.prefix ?? "") + out;
  }

  /** A deterministic RFC 4122 version-4 shaped uuid. */
  uuid(namespace: string): string {
    const rand = this.#stream(namespace);
    const bytes = Array.from({ length: 16 }, () => rand() & 0xff);
    bytes[6] = (bytes[6]! & 0x0f) | 0x40;
    bytes[8] = (bytes[8]! & 0x3f) | 0x80;
    const hex = bytes.map((b) => b.toString(16).padStart(2, "0")).join("");
    return `${hex.slice(0, 8)}-${hex.slice(8, 12)}-${hex.slice(12, 16)}-${hex.slice(16, 20)}-${hex.slice(20)}`;
  }

  /** Back to the start of every sequence, optionally under a new seed. */
  reset(seed?: string): void {
    if (seed !== undefined) this.#seed = seed;
    this.#counters.clear();
  }

  toJSON(): IdGeneratorState {
    return { seed: this.#seed, counters: Object.fromEntries(this.#counters) };
  }

  #stream(namespace: string): () => number {
    const n = this.next(namespace);
    return sfc32(cyrb128(`${this.#seed}\u0000${namespace}\u0000${n}`));
  }
}
