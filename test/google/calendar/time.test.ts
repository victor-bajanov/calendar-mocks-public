import { describe, expect, it } from "vitest";
import { formatDateTime, isTimeZone, localToInstant, parseInstant, parseLocal } from "../../../src/google/calendar/time.ts";
import { applyFields, FieldsSyntaxError, parseFields } from "../../../src/google/calendar/fields.ts";

describe("calendar time handling", () => {
  it("parses RFC 3339 with an offset only, to whole seconds", () => {
    expect(parseInstant("2026-01-07T09:00:00Z")).toBe(Date.UTC(2026, 0, 7, 9));
    expect(parseInstant("2026-01-07T20:00:00.999+11:00")).toBe(Date.UTC(2026, 0, 7, 9));
    expect(parseInstant("2026-01-07T09:00:00")).toBeNull();
    expect(parseInstant("2026-02-30T09:00:00Z")).toBeNull();
    expect(parseInstant("2026-01-07")).toBeNull();
  });

  it("formats with the zone's offset, including off-grid and negative half-hour zones", () => {
    const t = Date.UTC(2026, 0, 7, 9);
    expect(formatDateTime(t, "UTC")).toBe("2026-01-07T09:00:00Z");
    expect(formatDateTime(t, "Asia/Kathmandu")).toBe("2026-01-07T14:45:00+05:45");
    expect(formatDateTime(t, "America/St_Johns")).toBe("2026-01-07T05:30:00-03:30");
    expect(formatDateTime(t, "Australia/Lord_Howe")).toBe("2026-01-07T20:00:00+11:00");
    expect(formatDateTime(t, "Europe/London")).toBe("2026-01-07T09:00:00+00:00");
  });

  it("maps wall time to an instant across DST transitions", () => {
    // New York spring forward 2026-03-08 02:00 -> 03:00: 02:30 doesn't exist, moves forward.
    expect(localToInstant(parseLocal("2026-03-08T02:30:00")!, "America/New_York")).toBe(Date.UTC(2026, 2, 8, 7, 30));
    // Fall back 2026-11-01 01:30 happens twice: the earlier (EDT) instant.
    expect(localToInstant(parseLocal("2026-11-01T01:30:00")!, "America/New_York")).toBe(Date.UTC(2026, 10, 1, 5, 30));
    // Sydney, ordinary summer time.
    expect(localToInstant(parseLocal("2026-01-07T20:00:00")!, "Australia/Sydney")).toBe(Date.UTC(2026, 0, 7, 9));
    // A zone whose DST starts at local midnight (Santiago, 2026-09-06 00:00 -> 01:00).
    expect(localToInstant(parseLocal("2026-09-06T00:30:00")!, "America/Santiago")).toBe(Date.UTC(2026, 8, 6, 4, 30));
  });

  it("knows IANA zones", () => {
    expect(isTimeZone("Australia/Sydney")).toBe(true);
    expect(isTimeZone("Mars/Olympus")).toBe(false);
    expect(isTimeZone("")).toBe(false);
  });
});

describe("fields selections", () => {
  it("parses nested selections, paths and wildcards", () => {
    const value = { a: 1, b: { c: 2, d: 3 }, e: [{ f: 1, g: 2 }], h: { i: { j: 1, k: 2 } } };
    expect(applyFields(value, parseFields("a,b(c),e(g),h/i/k"))).toEqual({ a: 1, b: { c: 2 }, e: [{ g: 2 }], h: { i: { k: 2 } } });
    expect(applyFields(value, parseFields("b(*)"))).toEqual({ b: { c: 2, d: 3 } });
    expect(applyFields(value, parseFields("b(c),b(d)"))).toEqual({ b: { c: 2, d: 3 } });
    expect(applyFields(value, parseFields("missing"))).toEqual({});
  });

  it("refuses malformed selections", () => {
    for (const bad of ["a(", "a)", ",a", "a,,b", "a(b", "a//b", ""]) expect(() => parseFields(bad), bad).toThrow(FieldsSyntaxError);
  });
});
