/**
 * The fake's single time source. Every module reads "now" from here (token
 * expiry, channel expiry, mail `after:` filters, delivery delays), never from
 * `Date.now()` directly, so one setting moves the whole fake.
 *
 * The clock is the machine's real time plus an offset. It keeps ticking in
 * real time; jumps are explicit (`advance`, `setInstant`). A run pinned to a
 * chosen instant therefore still sees time pass between requests.
 */

/** An instant as epoch milliseconds or an ISO-8601 string. */
export type Instant = number | string;

export interface ClockOptions {
  /** Real-time source. Defaults to `Date.now`; tests inject their own. */
  realNow?: () => number;
  /** Start at this instant (sets the offset from the real time now). */
  startAt?: Instant;
  /** Start with this raw offset from real time, in ms. */
  offsetMs?: number;
}

export interface ClockChange {
  kind: "advance" | "set";
  /** Virtual instant just before the jump, epoch ms. */
  from: number;
  /** Virtual instant just after the jump, epoch ms. */
  to: number;
}

export type ClockListener = (change: ClockChange) => void;

/** Parses an `Instant` to epoch ms, refusing anything that isn't a date. */
export function toEpochMs(instant: Instant): number {
  const ms = typeof instant === "number" ? instant : Date.parse(instant);
  if (!Number.isFinite(ms)) {
    throw new Error(`invalid instant: ${String(instant)}`);
  }
  return ms;
}

export class Clock {
  readonly #realNow: () => number;
  #offsetMs: number;
  readonly #listeners = new Set<ClockListener>();

  constructor(options: ClockOptions = {}) {
    this.#realNow = options.realNow ?? Date.now;
    if (options.startAt !== undefined && options.offsetMs !== undefined) {
      throw new Error("Clock takes startAt or offsetMs, not both");
    }
    if (options.startAt !== undefined) {
      this.#offsetMs = toEpochMs(options.startAt) - this.#realNow();
    } else {
      const offset = options.offsetMs ?? 0;
      if (!Number.isFinite(offset)) throw new Error(`invalid offsetMs: ${offset}`);
      this.#offsetMs = offset;
    }
  }

  /** The virtual instant, epoch ms. */
  now(): number {
    return this.#realNow() + this.#offsetMs;
  }

  date(): Date {
    return new Date(this.now());
  }

  iso(): string {
    return this.date().toISOString();
  }

  /** Virtual minus real time, in ms. */
  get offsetMs(): number {
    return this.#offsetMs;
  }

  /** Jumps forward by `ms`. Backward moves go through `setInstant`. */
  advance(ms: number): void {
    if (!Number.isFinite(ms) || ms < 0) {
      throw new Error(`advance needs a finite, non-negative ms, got ${ms}`);
    }
    const from = this.now();
    this.#offsetMs += ms;
    this.#emit({ kind: "advance", from, to: this.now() });
  }

  /** Jumps to an absolute instant, earlier or later (snapshot restore). */
  setInstant(instant: Instant): void {
    const target = toEpochMs(instant);
    const from = this.now();
    this.#offsetMs = target - this.#realNow();
    this.#emit({ kind: "set", from, to: this.now() });
  }

  /**
   * Subscribes to jumps (not to real-time ticking). Modules with timers
   * (delivery delays, expiry) use this to re-evaluate after a jump. Returns
   * an unsubscribe function.
   */
  onChange(listener: ClockListener): () => void {
    this.#listeners.add(listener);
    return () => {
      this.#listeners.delete(listener);
    };
  }

  toJSON(): { now: string; nowMs: number; offsetMs: number } {
    const nowMs = this.now();
    return { now: new Date(nowMs).toISOString(), nowMs, offsetMs: this.#offsetMs };
  }

  #emit(change: ClockChange): void {
    for (const listener of this.#listeners) listener(change);
  }
}
