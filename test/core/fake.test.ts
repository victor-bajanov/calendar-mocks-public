import { describe, expect, it, vi } from "vitest";
import { Clock, createFake, defineModule, json, FakeHttpError, FakeUnimplementedError, assertKnownFields } from "../../src/index.ts";

const API = "https://api.example.test";

/** A tiny "provider" module: a notes collection with minted ids. */
const notes = defineModule({
  name: "notes",
  setup(ctx) {
    const state = ctx.state("notes", { init: () => ({ items: [] as { id: string; text: string; at: string }[] }) });
    ctx.route({
      name: "notes.create",
      method: "POST",
      host: "api.example.test",
      path: "/v1/notes",
      handler: async ({ request }) => {
        const body = (await request.json()) as { text: string };
        assertKnownFields(body, ["text"], "POST /v1/notes");
        const note = { id: ctx.ids.token("note", { length: 10 }), text: body.text, at: ctx.clock.iso() };
        state.get().items.push(note);
        return json(note, { status: 201 });
      },
    });
    ctx.route({
      name: "notes.get",
      method: "GET",
      host: "api.example.test",
      path: "/v1/notes/:noteId",
      query: ["fields"],
      handler: ({ params, caller }) => {
        const note = state.get().items.find((n) => n.id === params.noteId);
        if (!note) throw new FakeHttpError(404, { error: "not_found" });
        return json({ ...note, caller });
      },
    });
    ctx.route({
      name: "notes.page",
      method: "GET",
      host: "api.example.test",
      path: "/v1/pages",
      handler: ({ link }) => json({ next: link("https://api.example.test/v1/notes?pageToken=2&x=a%20b") }),
    });
    ctx.route({
      name: "notes.boom",
      method: "GET",
      host: "api.example.test",
      path: "/v1/boom",
      handler: () => {
        throw new Error("kaboom");
      },
    });
    ctx.route({
      name: "notes.unmodelled",
      method: "GET",
      host: "api.example.test",
      path: "/v1/unmodelled",
      handler: () => {
        throw new FakeUnimplementedError({ kind: "header", what: "header X-Mode on GET /v1/unmodelled" });
      },
    });
  },
});

const REAL = Date.UTC(2026, 0, 15, 12);
const PINNED = Date.UTC(2026, 0, 6, 10);

function makeFake(extra: Parameters<typeof createFake>[0] = {}) {
  return createFake({ seed: "s", clock: { realNow: () => REAL, startAt: PINNED }, modules: [notes], ...extra });
}

describe("createFake handle", () => {
  it("dispatches to a module's route and returns its response", async () => {
    const fake = makeFake();
    const res = await fake.handle(
      new Request(`${API}/v1/notes`, { method: "POST", body: JSON.stringify({ text: "hi" }) }),
    );
    expect(res.status).toBe(201);
    const note = (await res.json()) as { id: string; at: string };
    expect(note.at).toBe("2026-01-06T10:00:00.000Z");
    const got = await fake.handle(new Request(`${API}/v1/notes/${note.id}?fields=id`), { caller: "tester" });
    expect(await got.json()).toMatchObject({ id: note.id, text: "hi", caller: "tester" });
  });

  it("answers an unknown endpoint with 501 fake_unimplemented", async () => {
    const fake = makeFake();
    const res = await fake.handle(new Request(`${API}/v1/unknown`));
    expect(res.status).toBe(501);
    expect(await res.json()).toMatchObject({
      error: "fake_unimplemented",
      kind: "endpoint",
      what: "endpoint GET api.example.test/v1/unknown",
    });
  });

  it("answers an unknown host with 501 too", async () => {
    const fake = makeFake();
    expect((await fake.handle(new Request("https://elsewhere.example.test/v1/notes"))).status).toBe(501);
  });

  it("answers an undeclared query parameter on a known endpoint with 501", async () => {
    const fake = makeFake();
    const res = await fake.handle(new Request(`${API}/v1/notes/x?fields=id&pageToken=2`));
    expect(res.status).toBe(501);
    expect(await res.json()).toMatchObject({ kind: "query_parameter", parameter: "pageToken", route: "notes/notes.get" });
  });

  it("answers an unmodelled body field or header a handler meets with 501", async () => {
    const fake = makeFake();
    const res = await fake.handle(
      new Request(`${API}/v1/notes`, { method: "POST", body: JSON.stringify({ text: "x", colour: "red" }) }),
    );
    expect(res.status).toBe(501);
    expect(await res.json()).toMatchObject({ kind: "body_field", field: "colour" });
    expect(await (await fake.handle(new Request(`${API}/v1/unmodelled`))).json()).toMatchObject({ kind: "header" });
  });

  it("answers a significant request header the route doesn't model with 501", async () => {
    const fake = makeFake();
    const res = await fake.handle(new Request(`${API}/v1/notes/x`, { headers: { "If-None-Match": '"etag"' } }));
    expect(res.status).toBe(501);
    expect(await res.json()).toMatchObject({ kind: "header", header: "if-none-match", route: "notes/notes.get" });
  });

  it("lets a module mark a header of its own as significant", async () => {
    const fake = createFake({
      modules: [notes, defineModule({ name: "strict", setup: (ctx) => ctx.significantHeader("X-Strict-Mode") })],
    });
    expect((await fake.handle(new Request(`${API}/v1/pages`, { headers: { "x-strict-mode": "1" } }))).status).toBe(501);
    expect((await fake.handle(new Request(`${API}/v1/pages`, { headers: { "x-other": "1" } }))).status).toBe(200);
  });

  it("turns a thrown FakeHttpError into its response", async () => {
    const fake = makeFake();
    const res = await fake.handle(new Request(`${API}/v1/notes/missing`));
    expect(res.status).toBe(404);
    expect(await res.json()).toEqual({ error: "not_found" });
  });

  it("turns a handler crash into a 500 and journals the error", async () => {
    const fake = makeFake();
    const res = await fake.handle(new Request(`${API}/v1/boom`));
    expect(res.status).toBe(500);
    expect(await res.json()).toMatchObject({ error: "fake_internal_error", message: "kaboom" });
    expect(fake.journal.query({ route: "notes.boom" })[0]).toMatchObject({ status: 500, error: "kaboom" });
  });

  it("journals each request with caller, virtual time, route and both bodies", async () => {
    const fake = makeFake();
    await fake.handle(new Request(`${API}/v1/notes`, { method: "POST", body: '{"text":"a"}' }), { caller: "app" });
    await fake.handle(new Request(`${API}/v1/nope`));
    const [create, nope] = fake.journal.query();
    expect(create).toMatchObject({
      seq: 1,
      caller: "app",
      at: "2026-01-06T10:00:00.000Z",
      method: "POST",
      host: "api.example.test",
      path: "/v1/notes",
      module: "notes",
      route: "notes.create",
      status: 201,
      requestBody: '{"text":"a"}',
      unimplemented: null,
    });
    expect(JSON.parse(create!.responseBody!)).toMatchObject({ text: "a" });
    expect(create!.responseHeaders["content-type"]).toMatch(/json/);
    expect(nope).toMatchObject({ caller: "unknown", module: null, route: null, status: 501, requestBody: null });
    expect(nope!.unimplemented).toMatchObject({ kind: "endpoint" });
  });

  it("leaves the request body readable by the handler after journaling it", async () => {
    const fake = makeFake();
    const res = await fake.handle(new Request(`${API}/v1/notes`, { method: "POST", body: '{"text":"kept"}' }));
    expect(await res.json()).toMatchObject({ text: "kept" });
  });

  it("mints the same ids for the same seed and request sequence", async () => {
    const run = async () => {
      const fake = makeFake();
      const ids: string[] = [];
      for (const text of ["a", "b"]) {
        const res = await fake.handle(new Request(`${API}/v1/notes`, { method: "POST", body: JSON.stringify({ text }) }));
        ids.push(((await res.json()) as { id: string }).id);
      }
      return ids;
    };
    expect(await run()).toEqual(await run());
  });

  it("works as a fetch implementation, with a caller per fetcher", async () => {
    const fake = makeFake();
    const doFetch: typeof fetch = fake.fetch;
    const res = await doFetch(`${API}/v1/notes`, { method: "POST", body: '{"text":"f"}' });
    expect(res.status).toBe(201);
    const id = ((await res.json()) as { id: string }).id;
    const appFetch = fake.fetcher("app");
    expect(await (await appFetch(new URL(`${API}/v1/notes/${id}`))).json()).toMatchObject({ caller: "app" });
    expect(fake.journal.query().map((e) => e.caller)).toEqual(["unknown", "app"]);
  });

  it("builds links on the upstream origin by default", async () => {
    const fake = makeFake();
    const res = await fake.handle(new Request(`${API}/v1/pages`));
    expect(await res.json()).toEqual({ next: "https://api.example.test/v1/notes?pageToken=2&x=a%20b" });
  });

  it("builds links on the serving origin when the request came with a link base", async () => {
    const fake = makeFake();
    for (const linkBase of ["http://127.0.0.1:8788", "http://127.0.0.1:8788/"]) {
      const res = await fake.handle(new Request(`${API}/v1/pages`), { linkBase });
      expect(await res.json()).toEqual({ next: "http://127.0.0.1:8788/api.example.test/v1/notes?pageToken=2&x=a%20b" });
    }
    const viaFetcher = fake.fetcher("tester", { linkBase: "http://localhost:9000" });
    expect(await (await viaFetcher(`${API}/v1/pages`)).json()).toEqual({
      next: "http://localhost:9000/api.example.test/v1/notes?pageToken=2&x=a%20b",
    });
  });

  it("refuses to build a link from a relative URL", async () => {
    const fake = createFake({
      modules: [
        defineModule({
          name: "rel",
          setup: (ctx) =>
            ctx.route({ name: "r", method: "GET", host: "api.example.test", path: "/r", handler: ({ link }) => json({ l: link("/x") }) }),
        }),
      ],
    });
    const res = await fake.handle(new Request(`${API}/r`));
    expect(res.status).toBe(500);
  });

  it("exposes the clock, the store and the journal", () => {
    const fake = makeFake();
    expect(fake.clock.now()).toBe(PINNED);
    expect(fake.store.ids.seed).toBe("s");
    expect(fake.journal.lastSeq).toBe(0);
  });

  it("shares a ready-made Clock instead of making its own", () => {
    const clock = new Clock({ realNow: () => REAL, startAt: "2027-01-01T00:00:00Z" });
    const fake = makeFake({ clock });
    expect(fake.clock).toBe(clock);
    expect(fake.clock.iso()).toBe("2027-01-01T00:00:00.000Z");
  });

  it("runs on real time when given no clock", () => {
    const before = Date.now();
    expect(createFake().clock.now()).toBeGreaterThanOrEqual(before);
  });
});

describe("module registration", () => {
  it("namespaces each module's state slots by module name", () => {
    const fake = createFake({
      modules: [
        defineModule({ name: "alpha", setup: (ctx) => void ctx.state("events", { init: () => 1 }) }),
        defineModule({ name: "beta", setup: (ctx) => void ctx.state("events", { init: () => 2 }) }),
      ],
    });
    expect(fake.store.dump().slots).toEqual({ "alpha.events": 1, "beta.events": 2 });
  });

  it("refuses two modules of one name", () => {
    const m = defineModule({ name: "dup", setup: () => {} });
    expect(() => createFake({ modules: [m, m] })).toThrow(/module dup is already mounted/);
  });

  it("refuses a module name the journal or slot keys couldn't carry", () => {
    expect(() => defineModule({ name: "a/b", setup: () => {} })).toThrow(/module name/);
    expect(() => defineModule({ name: "", setup: () => {} })).toThrow(/module name/);
  });

  it("surfaces a route clash between modules at construction", () => {
    const route = (name: string) =>
      defineModule({
        name,
        setup: (ctx) =>
          ctx.route({ name: "r", method: "GET", host: "api.example.test", path: "/x", handler: () => new Response() }),
      });
    expect(() => createFake({ modules: [route("one"), route("two")] })).toThrow(/already registered by one/);
  });

  it("runs interceptors around matched routes, outermost first, with the route's identity", async () => {
    const order: string[] = [];
    const fake = createFake({
      modules: [
        notes,
        defineModule({
          name: "quirky",
          setup(ctx) {
            ctx.intercept(async (rctx, next) => {
              order.push(`outer:${rctx.module}/${rctx.route}`);
              const res = await next();
              order.push("outer:after");
              return res;
            });
            ctx.intercept(async (rctx, next) => {
              order.push("inner");
              if (new URL(rctx.request.url).searchParams.get("fields") === "throttle") {
                return json({ error: "rate_limited" }, { status: 429 });
              }
              return next();
            });
          },
        }),
      ],
    });
    await fake.handle(new Request(`${API}/v1/notes/x`));
    expect(order).toEqual(["outer:notes/notes.get", "inner", "outer:after"]);
    const throttled = await fake.handle(new Request(`${API}/v1/notes/x?fields=throttle`));
    expect(throttled.status).toBe(429);
    expect(fake.journal.query({ status: 429 })).toHaveLength(1);
    order.length = 0;
    await fake.handle(new Request(`${API}/v1/unknown`));
    expect(order).toEqual([]);
  });

  it("gives every module the shared clock, ids, directory and journal", () => {
    let seen: unknown;
    const fake = createFake({
      seed: "s",
      modules: [
        defineModule({
          name: "probe",
          setup(ctx) {
            seen = { clock: ctx.clock, directory: ctx.directory, journal: ctx.journal, store: ctx.store, ids: ctx.ids };
          },
        }),
      ],
    });
    expect(seen).toEqual({
      clock: fake.clock,
      directory: fake.store.directory,
      journal: fake.journal,
      store: fake.store,
      ids: fake.store.ids,
    });
  });

  it("lets a provider module set how its subjects look", () => {
    const fake = createFake({
      modules: [defineModule({ name: "p", setup: (ctx) => ctx.subjectGenerator("prov", () => "subject-1") })],
    });
    expect(fake.store.directory.addAccount({ provider: "prov", address: "a@example.test" }).subject).toBe("subject-1");
  });

  it("calls reset hooks on reset, after the store is emptied", () => {
    const hook = vi.fn();
    let slotValue: unknown;
    const fake = createFake({
      modules: [
        defineModule({
          name: "r",
          setup(ctx) {
            const s = ctx.state("n", { init: () => ({ n: 0 }) });
            s.get().n = 4;
            ctx.onReset(() => {
              hook();
              slotValue = s.get().n;
            });
          },
        }),
      ],
    });
    fake.reset();
    expect(hook).toHaveBeenCalledOnce();
    expect(slotValue).toBe(0);
  });
});

describe("outbound calls the fake makes", () => {
  /** A module that calls out, as a webhook dispatcher would. */
  const caller = defineModule({
    name: "pusher",
    setup(ctx) {
      ctx.route({
        name: "push",
        method: "POST",
        host: "api.example.test",
        path: "/push",
        handler: async () => {
          const res = await ctx.outbound(
            new Request("http://127.0.0.1:9999/hook", { method: "POST", body: '{"n":1}' }),
            { label: "deliver" },
          );
          return json({ delivered: res.status });
        },
      });
    },
  });

  it("go through the transport the host supplies, journaled as outbound", async () => {
    const seen: string[] = [];
    const fake = createFake({
      modules: [caller],
      outbound: async (input, init) => {
        const req = new Request(input, init);
        seen.push(`${req.method} ${req.url} ${await req.text()}`);
        return new Response("ok", { status: 202 });
      },
    });
    const res = await fake.handle(new Request(`${API}/push`, { method: "POST" }), { caller: "tester" });
    expect(await res.json()).toEqual({ delivered: 202 });
    expect(seen).toEqual(['POST http://127.0.0.1:9999/hook {"n":1}']);
    const out = fake.journal.query({ direction: "outbound" });
    expect(out).toHaveLength(1);
    expect(out[0]).toMatchObject({
      direction: "outbound",
      caller: "pusher",
      module: "pusher",
      route: "deliver",
      method: "POST",
      host: "127.0.0.1",
      path: "/hook",
      status: 202,
      requestBody: '{"n":1}',
      responseBody: "ok",
    });
    expect(fake.journal.query({ direction: "inbound" }).map((e) => e.route)).toEqual(["push"]);
  });

  it("fail closed when the host supplied no transport, and the failure is journaled", async () => {
    const fake = createFake({ modules: [caller] });
    const res = await fake.handle(new Request(`${API}/push`, { method: "POST" }));
    expect(res.status).toBe(500);
    const [out] = fake.journal.query({ direction: "outbound" });
    expect(out).toMatchObject({ status: 0, error: expect.stringMatching(/no outbound transport/) });
  });

  it("journal a transport failure with status 0 and rethrow it", async () => {
    const fake = createFake({
      modules: [caller],
      outbound: async () => {
        throw new Error("connection refused");
      },
    });
    const res = await fake.handle(new Request(`${API}/push`, { method: "POST" }));
    expect(await res.json()).toMatchObject({ error: "fake_internal_error", message: "connection refused" });
    expect(fake.journal.query({ direction: "outbound" })[0]).toMatchObject({ status: 0, error: "connection refused" });
  });
});

