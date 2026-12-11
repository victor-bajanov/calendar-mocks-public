import { describe, expect, it } from "vitest";
import { ALPHABETS, IdGenerator } from "../../src/core/ids.ts";

describe("IdGenerator", () => {
  it("counts per namespace from 1", () => {
    const ids = new IdGenerator("seed-a");
    expect(ids.next("event")).toBe(1);
    expect(ids.next("event")).toBe(2);
    expect(ids.next("mail")).toBe(1);
    expect(ids.next("event")).toBe(3);
  });

  it("gives the same sequence for the same seed", () => {
    const a = new IdGenerator("seed-a");
    const b = new IdGenerator("seed-a");
    const draw = (g: IdGenerator) => [
      g.token("event"),
      g.token("event", { length: 12, alphabet: ALPHABETS.hex }),
      g.uuid("tenant"),
      g.token("mail"),
    ];
    expect(draw(a)).toEqual(draw(b));
  });

  it("gives different tokens for different seeds and namespaces", () => {
    const a = new IdGenerator("seed-a");
    const b = new IdGenerator("seed-b");
    expect(a.token("event")).not.toBe(b.token("event"));
    const c = new IdGenerator("seed-a");
    expect(c.token("event")).not.toBe(c.token("mail"));
  });

  it("draws tokens of the requested length from the requested alphabet", () => {
    const ids = new IdGenerator("s");
    const t = ids.token("x", { length: 40, alphabet: ALPHABETS.base32hex });
    expect(t).toMatch(/^[0-9a-v]{40}$/);
    expect(ids.token("x")).toHaveLength(26);
    expect(ids.token("x", { alphabet: ALPHABETS.digits, length: 21 })).toMatch(/^\d{21}$/);
  });

  it("draws an optional prefix outside the random part", () => {
    const ids = new IdGenerator("s");
    expect(ids.token("x", { prefix: "tok_", length: 8 })).toMatch(/^tok_[0-9a-v]{8}$/);
  });

  it("never repeats a token across many draws", () => {
    const ids = new IdGenerator("s");
    const seen = new Set<string>();
    for (let i = 0; i < 20_000; i++) seen.add(ids.token("event", { length: 16 }));
    expect(seen.size).toBe(20_000);
  });

  it("draws RFC 4122 version-4 shaped uuids", () => {
    const ids = new IdGenerator("s");
    expect(ids.uuid("tenant")).toMatch(
      /^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/,
    );
  });

  it("refuses an empty alphabet or a non-positive length", () => {
    const ids = new IdGenerator("s");
    expect(() => ids.token("x", { alphabet: "" })).toThrow(/alphabet/);
    expect(() => ids.token("x", { length: 0 })).toThrow(/length/);
  });

  it("round-trips its state so a restored generator continues the same sequence", () => {
    const a = new IdGenerator("s");
    a.token("event");
    a.next("mail");
    const restored = IdGenerator.fromJSON(JSON.parse(JSON.stringify(a.toJSON())));
    expect(restored.token("event")).toBe(a.token("event"));
    expect(restored.next("mail")).toBe(a.next("mail"));
  });

  it("loads a state in place, so existing references continue it", () => {
    const a = new IdGenerator("s");
    a.token("event");
    const b = new IdGenerator("other");
    b.load(a.toJSON());
    expect(b.seed).toBe("s");
    expect(b.token("event")).toBe(a.token("event"));
  });

  it("resets to the start of the sequence, optionally under a new seed", () => {
    const ids = new IdGenerator("s");
    const first = ids.token("event");
    ids.reset();
    expect(ids.token("event")).toBe(first);
    ids.reset("other");
    expect(ids.seed).toBe("other");
    expect(ids.token("event")).toBe(new IdGenerator("other").token("event"));
  });
});
