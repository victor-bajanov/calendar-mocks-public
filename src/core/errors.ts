/**
 * Errors a handler can throw instead of building a response, and the shared
 * response helpers. The fake turns a thrown `FakeHttpError` into its
 * response and a thrown `FakeUnimplementedError` into a 501.
 */

type HeadersInit = ConstructorParameters<typeof Headers>[0];

export interface UnimplementedDetail {
  /** What kind of thing isn't modelled. */
  kind: "endpoint" | "query_parameter" | "body_field" | "header" | "behaviour" | "control" | "seed_section";
  /** One human-readable line, e.g. `query parameter "q" on GET host/path`. */
  what: string;
  method?: string;
  host?: string;
  path?: string;
  route?: string;
  parameter?: string;
  header?: string;
  field?: string;
}

/** A response with a JSON body. */
export function json(body: unknown, init: ResponseInit = {}): Response {
  const headers = new Headers(init.headers);
  if (!headers.has("content-type")) headers.set("content-type", "application/json; charset=utf-8");
  return new Response(JSON.stringify(body), { ...init, headers });
}

/** The fake's loud refusal of anything it doesn't model. */
export function unimplementedResponse(detail: UnimplementedDetail): Response {
  return json({ error: "fake_unimplemented", ...detail }, { status: 501 });
}

/** Thrown by a handler to answer with an arbitrary status and JSON body. */
export class FakeHttpError extends Error {
  readonly status: number;
  readonly body: unknown;
  readonly headers: HeadersInit | undefined;

  constructor(status: number, body: unknown, headers?: HeadersInit) {
    super(`fake HTTP ${status}: ${JSON.stringify(body)}`);
    this.name = "FakeHttpError";
    this.status = status;
    this.body = body;
    this.headers = headers;
  }

  toResponse(): Response {
    return json(this.body, { status: this.status, ...(this.headers ? { headers: this.headers } : {}) });
  }
}

/**
 * Thrown by a handler that meets something it doesn't model (a body field,
 * a header, a parameter value), so the run fails loudly with a 501.
 */
export class FakeUnimplementedError extends Error {
  readonly detail: UnimplementedDetail;

  constructor(detail: Omit<UnimplementedDetail, "kind"> & { kind?: UnimplementedDetail["kind"] }) {
    super(`fake_unimplemented: ${detail.what}`);
    this.name = "FakeUnimplementedError";
    this.detail = { kind: "behaviour", ...detail };
  }
}

/**
 * Refuses a JSON object carrying a field outside `known`, as a 501 naming
 * the first such field. For handlers that model a request body's fields.
 */
export function assertKnownFields(body: unknown, known: readonly string[], where: string): void {
  if (body === null || typeof body !== "object" || Array.isArray(body)) return;
  const allowed = new Set(known);
  for (const field of Object.keys(body)) {
    if (!allowed.has(field)) {
      throw new FakeUnimplementedError({
        kind: "body_field",
        field,
        what: `body field ${JSON.stringify(field)} on ${where}`,
      });
    }
  }
}
