/**
 * Rewrites captured exchanges into the placeholder grammar
 * (scripts/release/placeholder-grammar.md in the private repo; summarised in
 * README.md here). One `Scrubber` covers one capture set, so the same real
 * value maps to the same placeholder in every exchange of the set.
 *
 * Three layers, in order of trust:
 *   1. structure: the URL is split into host, path segments and query pairs,
 *      bodies are parsed (JSON, urlencoded forms, Gmail's raw MIME), and every
 *      header, key and value is scrubbed by what it is;
 *   2. key rules: a value under a known key (`summary`, `id`, `access_token`,
 *      `nextSyncToken`, `extendedProperties`, ...) gets that key's class;
 *   3. shape rules, over every remaining string: JWTs, live credential
 *      prefixes, URLs, addresses (also percent-encoded), GUIDs, Graph and
 *      Google id shapes, 21-digit subjects, dotted hostnames, bracketed tags.
 * Consumer terms (`terms`) are replaced first in every string and once more
 * over each finished exchange. The release leak guard is the backstop.
 */

import { FORMAT, type Body, type Exchange, type Headers } from "./capture.ts";

export type Provider = "google" | "microsoft" | "other";

export interface ScrubOptions {
  /** A consumer's private vocabulary (property names, run tags), replaced
   * case-insensitively wherever it appears. */
  terms?: readonly string[];
}

export interface ScrubbedExchange {
  provider: Provider;
  /** `<method>_<path segments>`, ids folded to `id`: a directory name. */
  endpoint: string;
  exchange: Exchange;
}

// --- hosts -----------------------------------------------------------------

/** Provider endpoint hosts the fake serves; they stay as recorded. */
const ENDPOINT_HOSTS = new Set([
  "www.googleapis.com",
  "oauth2.googleapis.com",
  "gmail.googleapis.com",
  "openidconnect.googleapis.com",
  "accounts.google.com",
  "graph.microsoft.com",
  "login.microsoftonline.com",
]);

const PUBLIC_TLDS = new Set(
  "com net org io dev app co au uk nz us ai is me info biz".split(" "),
);

const FILE_EXTENSIONS = /\.(?:ics|eml|json|txt|html?|pdf|png|jpe?g|gif|csv)$/i;

function isReservedHost(host: string): boolean {
  const h = host.toLowerCase();
  return (
    /(?:^|\.)(?:test|example|invalid|localhost)$/.test(h) ||
    /(?:^|\.)example\.(?:com|net|org)$/.test(h) ||
    h === "127.0.0.1" ||
    h === "[::1]"
  );
}

function keepHost(host: string): boolean {
  return ENDPOINT_HOSTS.has(host.toLowerCase()) || isReservedHost(host);
}

function providerOf(host: string): Provider {
  const h = host.toLowerCase();
  if (h.endsWith(".googleapis.com") || h === "accounts.google.com") return "google";
  if (h === "graph.microsoft.com" || h === "login.microsoftonline.com") return "microsoft";
  return "other";
}

// --- shapes ----------------------------------------------------------------

const JWT = String.raw`\beyJ[\w-]{5,}\.eyJ[\w-]{5,}\.[\w-]*`;
const CREDENTIAL = String.raw`\bya29\.[\w-]{10,}|\b1//0[\w-]{20,}|GOCSPX-[\w-]{10,}|\bM\.C\d{3}_[\w.!*-]{10,}`;
const URL_RE = String.raw`\b[a-z][a-z0-9+.-]*://[^\s"'<>\\]+`;
// `@`, or `%40` encoded any number of times (`%2540`, `%252540`).
const ADDRESS = String.raw`[A-Za-z0-9._+-]+(?:@|%(?:25)*40)(?!odata\.)(?:[A-Za-z0-9-]+\.)+[A-Za-z]{2,}`;
const GUID = String.raw`(?<![0-9A-Fa-f-])[0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12}(?![0-9A-Fa-f-])`;
const GRAPH_ID = String.raw`\bA[AQ]Mk[A-Za-z0-9_=-]{8,}|\bAAkALg[A-Za-z0-9_=-]{8,}`;
const GOOGLE_ID = String.raw`(?<![A-Za-z0-9])(?=[a-v0-9]*\d)(?=[a-v0-9]*[a-v])[a-v0-9]{20,}(?![A-Za-z0-9])`;
const SUBJECT = String.raw`(?<!\d)\d{21}(?!\d)`;
const HOST = String.raw`(?<![\w.@/%#$-])(?:[A-Za-z0-9-]+\.)+[A-Za-z][A-Za-z0-9-]*[A-Za-z](?![\w-]|\.[\w-])`;
const TAG = String.raw`\[[A-Za-z][\w-]*\]`;

const SHAPES = new RegExp(
  [JWT, CREDENTIAL, URL_RE, ADDRESS, GUID, GRAPH_ID, GOOGLE_ID, SUBJECT, HOST, TAG]
    .map((p) => `(${p})`)
    .join("|"),
  "g",
);

const GUID_PLACEHOLDER = /^00000000-0000-0000-0000-[0-9a-f]{12}$/i;
const IS_GUID = new RegExp(`^${GUID}$`);
const IS_JWT = new RegExp(`^${JWT}$`);
const IS_GRAPH_ID = new RegExp(`^(?:${GRAPH_ID})$`);
const INSTANCE = /^(.+)_(\d{8}(?:T\d{6}Z?)?)$/;
/** Path words and enum-like values: never an id. */
const WORD = /^[A-Za-z$][A-Za-z]{0,23}$/;
const EXT_PROP_ID = /^(\w+) \{([0-9A-Fa-f-]{36})\} Name (.+)$/;

// --- key classes -----------------------------------------------------------

const TOKEN_KEYS: Record<string, string> = {
  access_token: "access",
  refresh_token: "refresh",
  id_token: "id",
  client_secret: "secret",
  code_verifier: "verifier",
  assertion: "assertion",
  client_assertion: "assertion",
  state: "state",
  nonce: "nonce",
  clientState: "client-state",
  token: "token",
  key: "key",
  password: "secret",
  device_code: "code",
  user_code: "code",
  session_state: "state",
  "x-goog-channel-token": "channel-token",
  "x-ms-client-state": "client-state",
};

/** OAuth's authorization `code` is a credential in a query string or form;
 * in a JSON body `code` is a provider error code and stays. */
const PARAM_TOKEN_KEYS: Record<string, string> = { code: "code" };

const SYNC_KEYS: Record<string, string> = {
  nextSyncToken: "gsync",
  syncToken: "gsync",
  nextPageToken: "gpage",
  pageToken: "gpage",
  $deltatoken: "graph-delta",
  deltatoken: "graph-delta",
  $skiptoken: "graph-skip",
  skiptoken: "graph-skip",
};

const CLIENT_KEYS = new Set(["client_id", "clientId", "appId", "azp"]);
const ETAG_KEYS = new Set(["etag", "@odata.etag", "changeKey", "if-match", "if-none-match"]);

/** Free text: the whole value becomes `<Prefix> <n>`. */
const TEXT_KEYS: Record<string, string> = {
  summary: "Event",
  subject: "Subject",
  description: "Body",
  bodyPreview: "Body",
  content: "Body",
  location: "Place",
  displayName: "Name",
  name: "Name",
  given_name: "Name",
  family_name: "Name",
  snippet: "Text",
  comment: "Text",
  notes: "Text",
  title: "Text",
  q: "Text",
  $search: "Text",
  summaryOverride: "Text",
  categories: "Text",
  message: "Text",
  error_description: "Text",
  personalNotes: "Text",
};

/** Unknown JSON keys whose spaced values are structure, not free text. */
const KEEP_SPACED = /time ?zone|scope|^scp$|type$|format$|^kind$/i;

/** MIME and Gmail headers that carry `Display Name <address>` lists. */
const ADDRESS_HEADERS = /^(?:from|to|cc|bcc|reply-to|sender|delivered-to|return-path)$/i;

/** Keys whose value is an id; the kind names its placeholder class. */
const ID_KEYS: Record<string, string> = {
  id: "",
  eventId: "event",
  recurringEventId: "event",
  seriesMasterId: "event",
  threadId: "thread",
  messageId: "message",
  calendarId: "calendar",
  parentFolderId: "folder",
  conversationId: "conversation",
  resourceId: "resource",
  userId: "user",
  objectId: "user",
  oid: "user",
  tid: "tenant",
  sub: "sub",
  iCalUID: "ical",
  iCalUId: "ical",
  uid: "ical",
  "x-goog-resource-id": "resource",
  "x-goog-channel-id": "channel",
};

/** Path collections: the segment after one is an id of that kind. */
const COLLECTIONS: Record<string, string> = {
  events: "event",
  instances: "event",
  calendars: "calendar",
  calendarList: "calendar",
  calendarGroups: "calendar-group",
  messages: "message",
  threads: "thread",
  drafts: "draft",
  users: "user",
  channels: "channel",
  subscriptions: "subscription",
  mailFolders: "folder",
  attachments: "attachment",
  acl: "acl",
  labels: "label",
};

/** Keys some rule above owns; the free-text fallback skips them. */
const KNOWN_KEYS = new Set<string>([
  ...Object.keys(TOKEN_KEYS),
  ...Object.keys(PARAM_TOKEN_KEYS),
  ...Object.keys(SYNC_KEYS),
  ...CLIENT_KEYS,
  ...ETAG_KEYS,
  ...Object.keys(TEXT_KEYS),
  ...Object.keys(ID_KEYS),
  "raw",
  "data",
]);

/** `k=v&k=v` with no spaces: a urlencoded form, whatever the header says. */
const FORM_SHAPE = /^[\w.$%-]+=[^&\s]*(?:&[\w.$%-]+=[^&\s]*)*$/;

/** What a `--terms` term may not overlap: the placeholders this file mints,
 * the format tag, the endpoint hosts, URL structure and provider keys and
 * path words. A term is replaced as a substring, so one inside any of these
 * would corrupt the recording. */
const RESERVED: readonly string[] = [
  FORMAT,
  "user-0001@calendar-mocks.test",
  "room-0001@resource.calendar-mocks.test",
  "cal-0001@group.calendar-mocks.test",
  "host-0001.calendar-mocks.test",
  "00000000-0000-0000-0000-000000000001",
  "gevt-0001_20261118T000000Z gmsg-0001 gthr-0001 gcal-0001 gres-0001 gchan-0001 gid-0001",
  "gsub-0001 sub-0001 ical-0001 gsync-0001 gpage-0001 getag-0001 etag-0001 eid-0001 raw-0001",
  "graph-item-0001 graph-delta-0001 graph-skip-0001 graph-etag-0001 W/",
  "tok-access-0001 jwt-0001 client-0001 xprop-0001 xval-0001 term-0001 [tag-0001] id-0001",
  "Event 0001 Subject 0001 Body 0001 Place 0001 Name 0001 Text 0001",
  "https://www.googleapis.com/calendar/v3/calendars/primary/events",
  "https://graph.microsoft.com/v1.0/me/$metadata#microsoft.graph.event @odata.context",
  "http://localhost 127.0.0.1",
  ...ENDPOINT_HOSTS,
  ...KNOWN_KEYS,
  ...Object.keys(COLLECTIONS),
  ...Object.values(COLLECTIONS),
];

function googleIdPrefix(kind: string): string {
  switch (kind) {
    case "event":
      return "gevt";
    case "message":
      return "gmsg";
    case "thread":
      return "gthr";
    case "resource":
      return "gres";
    case "calendar":
      return "gcal";
    case "channel":
      return "gchan";
    case "sub":
      return "sub";
    case "ical":
      return "ical";
    default:
      return "gid";
  }
}

function graphIdPrefix(kind: string): string {
  if (kind === "sub" || kind === "ical") return kind;
  return `graph-${kind || "item"}`;
}

function pad(n: number): string {
  return String(n).padStart(4, "0");
}

function escapeRegExp(s: string): string {
  return s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function safeDecode(s: string): string {
  try {
    return decodeURIComponent(s);
  } catch {
    return s;
  }
}

/** Percent-encodes a path segment, leaving the sub-delims a path keeps. */
function encodeSegment(s: string, literalAt: boolean): string {
  let out = encodeURIComponent(s).replace(/%(24|3A|2C|3B|3D|2B|21|2A|27|28|29)/gi, (m) =>
    decodeURIComponent(m),
  );
  if (literalAt) out = out.replace(/%40/g, "@");
  return out;
}

interface Context {
  provider: Provider;
  /** The id kind of the request path's last collection (`event`, ...). */
  collection: string;
}

// --- the scrubber ----------------------------------------------------------

export class Scrubber {
  private readonly placeholders = new Map<string, string>();
  private readonly counters = new Map<string, number>();
  private readonly terms: RegExp | null;

  constructor(options: ScrubOptions = {}) {
    const terms = options.terms ?? [];
    for (const t of terms) {
      if (t.length < 3 || /["\\\s]/.test(t)) {
        throw new Error(
          `term ${JSON.stringify(t)}: terms need 3+ characters and no quote, backslash or space`,
        );
      }
      const clash = RESERVED.find((r) => r.toLowerCase().includes(t.toLowerCase()));
      if (clash !== undefined) {
        throw new Error(
          `term ${JSON.stringify(t)} would rewrite placeholders, the format tag or provider structure (${JSON.stringify(clash)})`,
        );
      }
    }
    this.terms =
      terms.length === 0
        ? null
        : new RegExp(
            [...terms]
              .sort((a, b) => b.length - a.length)
              .map(escapeRegExp)
              .join("|"),
            "gi",
          );
  }

  /** The placeholder for `real` in namespace `ns`, minting `<prefix><n>`. */
  private mint(ns: string, real: string, counter: string, make: (n: number) => string): string {
    const key = `${ns}\u0000${real}`;
    const known = this.placeholders.get(key);
    if (known !== undefined) return known;
    const n = (this.counters.get(counter) ?? 0) + 1;
    this.counters.set(counter, n);
    const value = make(n);
    this.placeholders.set(key, value);
    return value;
  }

  private known(ns: string, real: string): string | undefined {
    return this.placeholders.get(`${ns}\u0000${real}`);
  }

  private simple(ns: string, real: string, prefix: string): string {
    return this.mint(ns, real, prefix, (n) => `${prefix}-${pad(n)}`);
  }

  private text(prefix: string, real: string): string {
    if (real.trim() === "") return real;
    return this.mint(`text:${prefix}`, real, `text:${prefix}`, (n) => `${prefix} ${pad(n)}`);
  }

  private guid(real: string): string {
    if (GUID_PLACEHOLDER.test(real)) return real;
    return this.mint("guid", real.toLowerCase(), "guid", (n) =>
      `00000000-0000-0000-0000-${n.toString(16).padStart(12, "0")}`,
    );
  }

  private consumer(real: string, prefix: "xprop" | "term"): string {
    return this.simple("consumer", real.toLowerCase(), prefix);
  }

  private token(kind: string, real: string): string {
    if (real === "") return real;
    if (IS_JWT.test(real)) return this.simple("jwt", real, "jwt");
    return this.simple("tok", real, `tok-${kind}`);
  }

  private address(local: string, sep: string, domain: string): string {
    const d = domain.toLowerCase();
    if (/(?:^|\.)test$/.test(d)) return `${local}${sep}${domain}`;
    const real = `${local}@${d}`.toLowerCase();
    let placeholder: string;
    if (d === "resource.calendar.google.com") {
      placeholder = this.mint("addr", real, "room", (n) => `room-${pad(n)}@resource.calendar-mocks.test`);
    } else if (/^(?:group(?:\.v)?|import)\.calendar\.google\.com$/.test(d)) {
      placeholder = this.mint("addr", real, "cal", (n) => `cal-${pad(n)}@group.calendar-mocks.test`);
    } else {
      placeholder = this.mint("addr", real, "user", (n) => `user-${pad(n)}@calendar-mocks.test`);
    }
    return placeholder.replace("@", sep);
  }

  private host(real: string): string {
    if (keepHost(real)) return real;
    return this.mint("host", real.toLowerCase(), "host", (n) => `host-${pad(n)}.calendar-mocks.test`);
  }

  private etag(real: string, ctx: Context): string {
    const m = /^(W\/)?"(.*)"$/.exec(real);
    const inner = m ? m[2]! : real;
    if (inner === "" || /^\d+$/.test(inner)) return real;
    const prefix = ctx.provider === "microsoft" ? "graph-etag" : ctx.provider === "google" ? "getag" : "etag";
    const placeholder = this.simple("etag", inner, prefix);
    return m ? `${m[1] ?? ""}"${placeholder}"` : placeholder;
  }

  /** An id value: classified by shape first, then by `kind`. */
  private id(value: string, kind: string, ctx: Context): string {
    if (value === "") return value;
    const mapped = this.known("id", value);
    if (mapped !== undefined) return mapped;
    if (kind === "ical" && value.includes("@")) {
      const at = value.lastIndexOf("@");
      const domain = value.slice(at + 1);
      if (/(?:^|\.)test$/i.test(domain)) return value;
      return `${this.id(value.slice(0, at), "event", ctx)}@calendar-mocks.test`;
    }
    if (/@|%40/i.test(value) || /[\s:]/.test(value)) return this.str(value, ctx);
    if (IS_GUID.test(value)) return this.guid(value);
    if (IS_JWT.test(value)) return this.simple("jwt", value, "jwt");
    if (/^\d{21}$/.test(value)) return this.simple("id", value, "gsub");
    const instance = INSTANCE.exec(value);
    if (instance) return `${this.id(instance[1]!, kind, ctx)}_${instance[2]}`;
    if (/^\d+$/.test(value) || WORD.test(value)) return value;
    if (IS_GRAPH_ID.test(value) || ctx.provider === "microsoft") {
      const k = kind || ctx.collection;
      return this.simple("id", value, graphIdPrefix(k));
    }
    if (ctx.provider === "google" || kind === "resource" || kind === "channel") {
      return this.simple("id", value, googleIdPrefix(kind || ctx.collection));
    }
    return this.simple("id", value, kind === "sub" ? "sub" : "id");
  }

  /** Every shape rule over a free string. */
  str(s: string, ctx: Context): string {
    if (this.terms) s = s.replace(this.terms, (m) => this.consumer(m, "term"));
    return s.replace(SHAPES, (m, jwt, cred, url, addr, guid, graph, gid, sub, host, tag) => {
      if (jwt) return this.simple("jwt", m, "jwt");
      if (cred) return this.token(credentialKind(m), m);
      if (url) return this.url(m, ctx);
      if (addr) {
        const sep = /@|%(?:25)*40/i.exec(m)![0];
        const i = m.indexOf(sep);
        return this.address(m.slice(0, i), sep, m.slice(i + sep.length));
      }
      if (guid) return this.guid(m);
      if (graph) return this.simple("id", m, graphIdPrefix(ctx.provider === "microsoft" ? ctx.collection : ""));
      if (gid) return this.known("id", m) ?? this.simple("id", m, "gevt");
      if (sub) return this.simple("id", m, "gsub");
      if (host) return this.bareHost(m);
      if (tag) return `[${this.simple("tag", m.toLowerCase(), "tag")}]`;
      return m;
    });
  }

  private bareHost(m: string): string {
    if (keepHost(m) || FILE_EXTENSIONS.test(m) || /^microsoft\.graph\./i.test(m)) return m;
    const last = m.slice(m.lastIndexOf(".") + 1);
    const shouted = last === last.toUpperCase();
    const lower = last === last.toLowerCase();
    // A mixed-case last label is a scope (`User.Read`), unless it is a TLD.
    if (!shouted && !lower && !PUBLIC_TLDS.has(last.toLowerCase())) return m;
    return this.host(m);
  }

  /** A URL: host, path segments, query pairs and fragment, each by kind. */
  url(u: string, ctx: Context): string {
    const m = /^([a-z][a-z0-9+.-]*:\/\/)([^/?#]*)([^?#]*)(\?[^#]*)?(#.*)?$/i.exec(u);
    if (!m) return u;
    const [, scheme, authority, path, query, hash] = m;
    const hostPort = /^(?:[^@]*@)?(\[[^\]]*\]|[^:]*)(:\d+)?$/.exec(authority!);
    const host = hostPort ? this.host(hostPort[1]!) + (hostPort[2] ?? "") : authority!;
    const sub: Context = { ...ctx, provider: providerOf(hostPort?.[1] ?? "") };
    if (sub.provider === "other") sub.provider = ctx.provider;
    const { scrubbed } = this.path(path!, sub);
    return (
      scheme +
      host +
      scrubbed +
      (query ? "?" + this.query(query.slice(1), sub) : "") +
      (hash ? this.str(hash, sub) : "")
    );
  }

  /** Path segments; `changed[i]` marks a segment that held an id. */
  path(path: string, ctx: Context): { scrubbed: string; changed: boolean[] } {
    const segments = path.split("/");
    const changed: boolean[] = [];
    let prev = "";
    const out = segments.map((seg) => {
      const decoded = safeDecode(seg);
      const kind = COLLECTIONS[prev];
      const value =
        kind !== undefined && !COLLECTIONS[decoded] ? this.id(decoded, kind, ctx) : this.str(decoded, ctx);
      prev = decoded;
      changed.push(value !== decoded);
      return value === decoded ? seg : encodeSegment(value, seg.includes("@"));
    });
    return { scrubbed: out.join("/"), changed };
  }

  /** `k=v&...` keeping order and the raw form of untouched pairs. */
  private query(q: string, ctx: Context): string {
    return q
      .split("&")
      .map((pair) => {
        const eq = pair.indexOf("=");
        if (eq < 0) return pair;
        const k = pair.slice(0, eq);
        const v = safeDecode(pair.slice(eq + 1));
        const value = this.param(safeDecode(k), v, ctx);
        return value === v ? pair : `${k}=${encodeURIComponent(value)}`;
      })
      .join("&");
  }

  /** A query parameter or form field value, by its name. */
  private param(key: string, value: string, ctx: Context): string {
    if (key === "eid") return this.eid(value, ctx);
    const tok = PARAM_TOKEN_KEYS[key];
    if (tok !== undefined) return this.token(tok, value);
    if (key === "$filter" || key === "filter" || key === "$orderby" || key === "$expand") return this.odata(value, ctx);
    if (key === "privateExtendedProperty" || key === "sharedExtendedProperty") {
      const eq = value.indexOf("=");
      if (eq > 0) {
        return `${this.consumer(value.slice(0, eq), "xprop")}=${this.simple("xval", value.slice(eq + 1), "xval")}`;
      }
    }
    // As in JSON: a spaced value under a key nobody knows is free text.
    if (/\s/.test(value) && !KNOWN_KEYS.has(key) && !KEEP_SPACED.test(key)) return this.text("Text", value);
    return this.keyed(key, value, ctx);
  }

  /** OData expressions: every quoted literal is scrubbed (extended-property
   * ids, ids and addresses by shape, anything else as free text); dates and
   * numbers stay. */
  private odata(expr: string, ctx: Context): string {
    return expr.replace(/'((?:[^']|'')*)'/g, (_m, lit: string) => {
      if (lit === "" || /^\d{4}-\d\d-\d\d/.test(lit) || /^\d+$/.test(lit)) return `'${lit}'`;
      const ext = EXT_PROP_ID.exec(lit);
      if (ext) return `'${ext[1]} {${this.guid(ext[2]!)}} Name ${this.consumer(ext[3]!, "xprop")}'`;
      // A spaced literal is text even when it holds a host or an address.
      if (/\s/.test(lit)) return `'${this.text("Text", lit)}'`;
      const shaped = this.str(lit, ctx);
      return `'${shaped !== lit ? shaped : this.text("Text", lit)}'`;
    });
  }

  /** `Display Name <address>, ...`: names become `Name <n>`. */
  private addressList(value: string, ctx: Context): string {
    return value.replace(/(?:"[^"]*"|[^,])+/g, (item) => {
      const m = /^(\s*)(?:(")([^"]*)"|([^<"]*?))(\s*)<([^>]*)>(\s*)$/.exec(item);
      if (!m) return this.str(item, ctx);
      const [, lead, quote, quoted, bare, gap, address, trail] = m;
      const name = quoted ?? bare ?? "";
      const scrubbedName = name.trim() === "" ? name : this.text("Name", name);
      const shown = quote ? `"${scrubbedName}"` : scrubbedName;
      return `${lead}${shown}${gap}<${this.str(address!, ctx)}>${trail}`;
    });
  }

  /** A Gmail part body (`payload.parts[].body.data`, base64url): replaced
   * whole, like a MIME body. */
  private partData(value: string): string {
    return Buffer.from(this.text("Body", value), "utf8").toString("base64url");
  }

  /** Google's `eid`: base64 of `<event id> <calendar id>`. */
  private eid(value: string, ctx: Context): string {
    const text = Buffer.from(value, "base64").toString("utf8");
    const parts = text.split(" ");
    if (parts.length !== 2 || !/^[\x20-\x7e]+$/.test(text)) {
      return this.simple("eid", value, "eid");
    }
    const scrubbed = `${this.id(parts[0]!, "event", ctx)} ${this.id(parts[1]!, "calendar", ctx)}`;
    return Buffer.from(scrubbed, "utf8").toString("base64").replace(/=+$/, "");
  }

  /** A string under a known key, else the shape rules. */
  private keyed(key: string, value: string, ctx: Context): string {
    const tok = TOKEN_KEYS[key];
    if (tok !== undefined) return this.token(tok, value);
    const sync = SYNC_KEYS[key];
    if (sync !== undefined) return value === "" ? value : this.simple("sync", value, sync);
    if (CLIENT_KEYS.has(key)) {
      return IS_GUID.test(value) ? this.guid(value) : this.simple("client", value, "client");
    }
    if (ETAG_KEYS.has(key)) return this.etag(value, ctx);
    const text = TEXT_KEYS[key];
    if (text !== undefined) return this.text(text, value);
    const idKind = ID_KEYS[key];
    if (idKind !== undefined) return this.id(value, idKind, ctx);
    if (key === "raw") return this.mime(value, ctx);
    return this.str(value, ctx);
  }

  /** Gmail's `raw`: base64url MIME. Headers keep their names; the subject
   * and the body become placeholders. */
  private mime(value: string, ctx: Context): string {
    const text = Buffer.from(value, "base64url").toString("utf8");
    const split = /\r?\n\r?\n/.exec(text);
    if (!split) return this.simple("raw", value, "raw");
    const nl = split[0].startsWith("\r\n") ? "\r\n" : "\n";
    const head = text
      .slice(0, split.index)
      .split(/\r?\n/)
      .map((line) => {
        const h = /^(Subject):\s?(.*)$/i.exec(line);
        if (h) return `${h[1]}: ${this.text("Subject", h[2]!)}`;
        const a = /^([\w-]+):(\s?)(.*)$/.exec(line);
        if (a && ADDRESS_HEADERS.test(a[1]!)) return `${a[1]}:${a[2]}${this.addressList(a[3]!, ctx)}`;
        return this.str(line, ctx);
      })
      .join(nl);
    const rest = text.slice(split.index + split[0].length);
    const out = `${head}${split[0]}${rest === "" ? "" : this.text("Body", rest)}`;
    return Buffer.from(out, "utf8").toString("base64url");
  }

  /** A JSON value under `key`. */
  private walk(value: unknown, key: string, ctx: Context): unknown {
    if (typeof value === "string") {
      if (/\s/.test(value) && !KNOWN_KEYS.has(key) && !KEEP_SPACED.test(key)) {
        return this.text("Text", value);
      }
      return this.keyed(key, value, ctx);
    }
    if (Array.isArray(value)) return value.map((v) => this.walk(v, key, ctx));
    if (typeof value !== "object" || value === null) return value;
    const obj = value as Record<string, unknown>;
    if (key === "extendedProperties") return this.googleExtended(obj, ctx);
    const keys = Object.keys(obj);
    if (keys.length === 2 && "name" in obj && "value" in obj && typeof obj.name === "string") {
      // A header pair (Gmail `payload.headers`): the name is structure.
      const v = obj.value;
      return {
        name: obj.name,
        value:
          typeof v !== "string"
            ? this.walk(v, "value", ctx)
            : /^subject$/i.test(obj.name)
              ? this.text("Subject", v)
              : ADDRESS_HEADERS.test(obj.name)
                ? this.addressList(v, ctx)
                : this.str(v, ctx),
      };
    }
    if ((key === "singleValueExtendedProperties" || key === "multiValueExtendedProperties") && "id" in obj) {
      return this.graphExtended(obj, ctx);
    }
    const out: Record<string, unknown> = {};
    for (const [k, v] of Object.entries(obj)) {
      out[this.str(k, ctx)] =
        key === "body" && k === "data" && typeof v === "string" ? this.partData(v) : this.walk(v, k, ctx);
    }
    return out;
  }

  private googleExtended(obj: Record<string, unknown>, ctx: Context): unknown {
    const out: Record<string, unknown> = {};
    for (const [scope, props] of Object.entries(obj)) {
      if (typeof props !== "object" || props === null || Array.isArray(props)) {
        out[scope] = this.walk(props, scope, ctx);
        continue;
      }
      const scrubbed: Record<string, unknown> = {};
      for (const [name, v] of Object.entries(props as Record<string, unknown>)) {
        scrubbed[this.consumer(name, "xprop")] =
          typeof v === "string" ? this.simple("xval", v, "xval") : this.walk(v, name, ctx);
      }
      out[scope] = scrubbed;
    }
    return out;
  }

  private graphExtended(obj: Record<string, unknown>, ctx: Context): unknown {
    const out: Record<string, unknown> = {};
    for (const [k, v] of Object.entries(obj)) {
      if (k === "id" && typeof v === "string") {
        const m = EXT_PROP_ID.exec(v);
        out[k] = m ? `${m[1]} {${this.guid(m[2]!)}} Name ${this.consumer(m[3]!, "xprop")}` : this.str(v, ctx);
      } else if (k === "value" && typeof v === "string") {
        out[k] = this.simple("xval", v, "xval");
      } else if (k === "value" && Array.isArray(v)) {
        out[k] = v.map((x) => (typeof x === "string" ? this.simple("xval", x, "xval") : x));
      } else {
        out[k] = this.walk(v, k, ctx);
      }
    }
    return out;
  }

  private headers(h: Headers, ctx: Context): Headers {
    const out: Headers = {};
    for (const [name, value] of Object.entries(h)) {
      if (name === "cookie" || name === "set-cookie") continue;
      const one = (v: string): string => {
        if (name === "authorization" || name === "proxy-authorization") {
          const sp = v.indexOf(" ");
          const scheme = sp < 0 ? "" : v.slice(0, sp);
          const cred = sp < 0 ? v : v.slice(sp + 1);
          const kind = /^basic$/i.test(scheme) ? "basic" : "access";
          return (scheme ? `${scheme} ` : "") + this.token(kind, cred);
        }
        return this.keyed(name, v, ctx);
      };
      out[name] = Array.isArray(value) ? value.map(one) : one(value);
    }
    return out;
  }

  private body(body: Body, ctx: Context): Body {
    if (body === null) return null;
    if ("json" in body) return { json: this.walk(body.json, "", ctx) };
    if ("form" in body) return { form: this.form(body.form, ctx) };
    // The content type is not trusted: a token body sent as text/plain (or
    // with no header) still gets its key rules.
    const trimmed = body.text.trim();
    if (trimmed.startsWith("{") || trimmed.startsWith("[")) {
      try {
        return { json: this.walk(JSON.parse(body.text), "", ctx) };
      } catch {
        // Not JSON after all: try the other forms.
      }
    }
    if (FORM_SHAPE.test(trimmed)) {
      const params = new URLSearchParams(body.text);
      const keys = [...params.keys()];
      if (new Set(keys).size === keys.length) {
        return { form: this.form(Object.fromEntries(params), ctx) };
      }
    }
    return { text: this.str(body.text, ctx) };
  }

  private form(form: Record<string, string>, ctx: Context): Record<string, string> {
    const out: Record<string, string> = {};
    for (const [k, v] of Object.entries(form)) out[k] = this.param(k, v, ctx);
    return out;
  }

  /** One exchange, scrubbed in order: URL, request headers and body, then
   * response headers and body. */
  exchange(e: Exchange): ScrubbedExchange {
    const m = /^[a-z][a-z0-9+.-]*:\/\/(?:[^@/?#]*@)?(\[[^\]]*\]|[^:/?#]*)[^/?#]*([^?#]*)/i.exec(e.request.url);
    const host = m?.[1] ?? "";
    const rawPath = m?.[2] ?? "";
    let collection = "";
    for (const seg of rawPath.split("/")) {
      const kind = COLLECTIONS[safeDecode(seg)];
      if (kind !== undefined) collection = kind;
    }
    const ctx: Context = { provider: providerOf(host), collection };
    const url = this.url(e.request.url, ctx);
    const { changed } = this.path(rawPath, ctx);
    const segs = rawPath.split("/");
    const parts = segs
      .map((s, i) => (changed[i] ? "id" : safeDecode(s).replace(/[^A-Za-z0-9_-]+/g, "-")))
      .filter((s) => s !== "");
    const endpoint = [e.request.method.toLowerCase(), ...parts].join("_");
    const scrubbed: Exchange = {
      format: FORMAT,
      request: {
        method: e.request.method,
        url,
        headers: this.headers(e.request.headers, ctx),
        body: this.body(e.request.body, ctx),
      },
      response: {
        status: e.response.status,
        headers: this.headers(e.response.headers, ctx),
        body: this.body(e.response.body, ctx),
      },
    };
    return { provider: ctx.provider, endpoint, exchange: this.finalTerms(scrubbed) };
  }

  /** Terms hidden where the walk can't see them (inside a key rule's
   * output, say) are replaced over the finished exchange. Terms carry no
   * quote or backslash, so this can't break the JSON. */
  private finalTerms(e: Exchange): Exchange {
    if (!this.terms) return e;
    const text = JSON.stringify(e);
    const out = text.replace(this.terms, (m) => this.consumer(m, "term"));
    return out === text ? e : (JSON.parse(out) as Exchange);
  }
}

function credentialKind(m: string): string {
  if (m.startsWith("ya29.")) return "access";
  if (m.startsWith("GOCSPX-")) return "secret";
  return "refresh";
}

/** Scrubs one capture set (in the order given) with one shared mapping. */
export function scrubCaptureSet(
  exchanges: readonly Exchange[],
  options: ScrubOptions = {},
): ScrubbedExchange[] {
  const s = new Scrubber(options);
  return exchanges.map((e) => s.exchange(e));
}
