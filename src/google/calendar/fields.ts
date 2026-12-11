/**
 * Google's partial-response `fields` parameter: `a,b(c,d),e/f,*`. A
 * selection keeps only the named keys; a sub-selection applies to the
 * value's keys (to each element when it is an array); `a/b` is `a(b)`; `*`
 * keeps every key. Keys a value doesn't have are skipped, and an empty
 * result is `{}`, as Google answers.
 */

export type Selection = Map<string, Selection | true>;

export class FieldsSyntaxError extends Error {}

/** Parses a `fields` value; throws `FieldsSyntaxError` when it doesn't parse. */
export function parseFields(text: string): Selection {
  let i = 0;
  const NAME = /[A-Za-z0-9_@*.$-]/;

  const name = (): string => {
    const start = i;
    while (i < text.length && NAME.test(text[i]!)) i++;
    if (i === start) throw new FieldsSyntaxError(`expected a field name at ${start}`);
    return text.slice(start, i);
  };

  const merge = (into: Selection, key: string, value: Selection | true): void => {
    const prev = into.get(key);
    if (prev === true || value === true) into.set(key, true);
    else if (prev === undefined) into.set(key, value);
    else for (const [k, v] of value) merge(prev, k, v);
  };

  const list = (depth: number): Selection => {
    const out: Selection = new Map();
    for (;;) {
      // A path a/b/c, optionally followed by (sub-selection).
      const path = [name()];
      while (text[i] === "/") {
        i++;
        path.push(name());
      }
      let leaf: Selection | true = true;
      if (text[i] === "(") {
        i++;
        leaf = list(depth + 1);
        if (text[i] !== ")") throw new FieldsSyntaxError(`expected ')' at ${i}`);
        i++;
      }
      let value: Selection | true = leaf;
      for (let p = path.length - 1; p >= 1; p--) value = new Map([[path[p]!, value]]);
      merge(out, path[0]!, value);
      if (text[i] === ",") {
        i++;
        continue;
      }
      if (depth > 0 && text[i] === ")") return out;
      if (depth === 0 && i === text.length) return out;
      throw new FieldsSyntaxError(`unexpected ${JSON.stringify(text[i] ?? "end")} at ${i}`);
    }
  };

  const trimmed = text.replace(/\s+/g, "");
  if (trimmed !== text) return parseFields(trimmed);
  return list(0);
}

function isObject(v: unknown): v is Record<string, unknown> {
  return v !== null && typeof v === "object" && !Array.isArray(v);
}

/** `value` reduced to `selection`. */
export function applyFields(value: unknown, selection: Selection): unknown {
  if (Array.isArray(value)) return value.map((v) => applyFields(v, selection));
  if (!isObject(value)) return value;
  const out: Record<string, unknown> = {};
  const star = selection.get("*");
  for (const [key, v] of Object.entries(value)) {
    const sel = selection.get(key) ?? star;
    if (sel === undefined) continue;
    out[key] = sel === true ? v : applyFields(v, sel);
  }
  return out;
}
