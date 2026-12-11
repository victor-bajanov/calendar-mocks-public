import { describe, expect, it } from "vitest";
import { Clock } from "../../src/core/clock.ts";

/** A controllable stand-in for the machine's real time. */
function realTime(start: number) {
  let t = start;
  return {
    now: () => t,
    tick: (ms: number) => {
      t += ms;
    },
  };
}

const REAL = Date.UTC(2026, 0, 15, 12, 0, 0); // a Thursday
const PINNED = Date.UTC(2026, 0, 6, 10, 0, 0); // a Tuesday

describe("Clock", () => {
  it("tracks real time when no offset is given", () => {
    const real = realTime(REAL);
    const clock = new Clock({ realNow: real.now });
    expect(clock.now()).toBe(REAL);
    expect(clock.offsetMs).toBe(0);
  });

  it("uses Date.now as the default real-time source", () => {
    const clock = new Clock();
    const before = Date.now();
    const now = clock.now();
    expect(now).toBeGreaterThanOrEqual(before);
    expect(now).toBeLessThanOrEqual(Date.now());
  });

  it("starts at a pinned instant and keeps ticking in real time", () => {
    const real = realTime(REAL);
    const clock = new Clock({ realNow: real.now, startAt: PINNED });
    expect(clock.now()).toBe(PINNED);
    expect(clock.offsetMs).toBe(PINNED - REAL);
    real.tick(1500);
    expect(clock.now()).toBe(PINNED + 1500);
  });

  it("accepts an ISO string as the start instant", () => {
    const real = realTime(REAL);
    const clock = new Clock({ realNow: real.now, startAt: "2026-01-06T10:00:00Z" });
    expect(clock.now()).toBe(PINNED);
  });

  it("accepts a raw offset", () => {
    const real = realTime(REAL);
    const clock = new Clock({ realNow: real.now, offsetMs: -60_000 });
    expect(clock.now()).toBe(REAL - 60_000);
  });

  it("refuses both a start instant and an offset", () => {
    expect(() => new Clock({ startAt: PINNED, offsetMs: 5 })).toThrow(/startAt.*offsetMs|offsetMs.*startAt/);
  });

  it("refuses an unparseable instant", () => {
    expect(() => new Clock({ startAt: "not a date" })).toThrow(/instant/);
  });

  it("advances by an explicit forward jump and keeps ticking", () => {
    const real = realTime(REAL);
    const clock = new Clock({ realNow: real.now, startAt: PINNED });
    clock.advance(3 * 86_400_000);
    expect(clock.now()).toBe(PINNED + 3 * 86_400_000);
    real.tick(10);
    expect(clock.now()).toBe(PINNED + 3 * 86_400_000 + 10);
  });

  it("refuses a negative or non-finite advance", () => {
    const clock = new Clock();
    expect(() => clock.advance(-1)).toThrow(/advance/);
    expect(() => clock.advance(Number.NaN)).toThrow(/advance/);
  });

  it("sets an absolute instant, earlier or later", () => {
    const real = realTime(REAL);
    const clock = new Clock({ realNow: real.now });
    clock.setInstant(PINNED);
    expect(clock.now()).toBe(PINNED);
    clock.setInstant("2027-03-01T00:00:00.000Z");
    expect(clock.iso()).toBe("2027-03-01T00:00:00.000Z");
  });

  it("returns a Date and an ISO string of the same instant", () => {
    const real = realTime(REAL);
    const clock = new Clock({ realNow: real.now, startAt: PINNED });
    expect(clock.date().getTime()).toBe(PINNED);
    expect(clock.iso()).toBe("2026-01-06T10:00:00.000Z");
  });

  it("notifies listeners of every jump, with the instants before and after", () => {
    const real = realTime(REAL);
    const clock = new Clock({ realNow: real.now, startAt: PINNED });
    const seen: unknown[] = [];
    const off = clock.onChange((e) => seen.push(e));
    clock.advance(1000);
    clock.setInstant(PINNED);
    off();
    clock.advance(5);
    expect(seen).toEqual([
      { kind: "advance", from: PINNED, to: PINNED + 1000 },
      { kind: "set", from: PINNED + 1000, to: PINNED },
    ]);
  });

  it("describes itself as plain JSON", () => {
    const real = realTime(REAL);
    const clock = new Clock({ realNow: real.now, startAt: PINNED });
    expect(clock.toJSON()).toEqual({
      now: "2026-01-06T10:00:00.000Z",
      nowMs: PINNED,
      offsetMs: PINNED - REAL,
    });
  });
});
