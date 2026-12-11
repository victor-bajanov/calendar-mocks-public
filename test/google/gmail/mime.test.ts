import { describe, expect, it } from "vitest";
import { decodeWords, parseAddressList, parseMime, renderRaw, summarise } from "../../../src/google/gmail/mime.ts";
import { ICS, alternative, withIcs } from "./helpers.ts";

const text = (b: Uint8Array | null) => (b === null ? null : new TextDecoder().decode(b));

describe("RFC 822 / MIME parsing", () => {
  it("parses a multipart/alternative message into headers and parts", () => {
    const m = parseMime(alternative({ from: "Ann <ann@example.test>", to: "bob@example.test", subject: "Hi", text: "plain ü", html: "<b>html</b>" }));
    expect(m.mimeType).toBe("multipart/alternative");
    expect(m.headers.map((h) => h.name)).toEqual(["From", "To", "Subject", "MIME-Version", "Content-Type"]);
    expect(m.parts.map((p) => p.mimeType)).toEqual(["text/plain", "text/html"]);
    expect(text(m.parts[0]!.body)).toBe("plain ü");
    expect(text(m.parts[1]!.body)).toBe("<b>html</b>");
  });

  it("unfolds headers and decodes RFC 2047 encoded words (B and Q, split words joined)", () => {
    const raw = "Subject: =?UTF-8?B?UGxhbm5pbmcg4oCU?=\r\n =?UTF-8?B?IHdlZWs=?=\r\nX-Q: =?utf-8?q?caf=C3=A9_time?= ok\r\nTo: a@example.test\r\n\r\nbody";
    const m = parseMime(raw);
    expect(decodeWords(m.headers.find((h) => h.name === "Subject")!.value)).toBe("Planning — week");
    expect(decodeWords(m.headers.find((h) => h.name === "X-Q")!.value)).toBe("café time ok");
    expect(m.mimeType).toBe("text/plain");
    expect(text(m.body)).toBe("body");
  });

  it("decodes base64 and quoted-printable bodies by charset", () => {
    const raw = [
      "To: a@example.test",
      'Content-Type: multipart/alternative; boundary="b"',
      "",
      "--b",
      "Content-Type: text/plain; charset=utf-8",
      "Content-Transfer-Encoding: quoted-printable",
      "",
      "caf=C3=A9 and a soft=",
      " break",
      "--b",
      "Content-Type: text/html; charset=iso-8859-1",
      "Content-Transfer-Encoding: base64",
      "",
      Buffer.from([0x3c, 0x70, 0x3e, 0xe9, 0x3c, 0x2f, 0x70, 0x3e]).toString("base64"),
      "--b--",
    ].join("\r\n");
    const s = summarise(parseMime(raw));
    expect(s.text).toBe("café and a soft break");
    expect(s.html).toBe("<p>é</p>");
  });

  it("finds attachments (a leaf with a filename) with their content as base64", () => {
    const s = summarise(parseMime(withIcs({ to: "b@example.test", subject: "Invite" })));
    expect(s.text).toBe("See the invite.");
    expect(s.html).toBe("<p>See the invite.</p>");
    expect(s.attachments).toEqual([
      { filename: "invite.ics", contentType: "text/calendar", contentBase64: Buffer.from(ICS).toString("base64"), contentId: null, inline: false },
    ]);
  });

  it("parses address lists with display names, quotes, groups of commas and encoded names", () => {
    expect(parseAddressList('"Example, Ann" <Ann@Example.test>, bob@example.test, =?UTF-8?B?w4l2YQ==?= <eva@example.test>')).toEqual([
      { name: "Example, Ann", address: "ann@example.test" },
      { name: null, address: "bob@example.test" },
      { name: "Éva", address: "eva@example.test" },
    ]);
    expect(parseAddressList("")).toEqual([]);
  });

  it("renders a structured message to RFC 822 that parses back to the same content", () => {
    const raw = renderRaw({
      headers: [
        { name: "From", value: "Ann <ann@example.test>" },
        { name: "To", value: "bob@example.test" },
        { name: "Subject", value: "Grüße" },
      ],
      text: "hello ü",
      html: "<p>hello</p>",
      attachments: [{ filename: "a.ics", contentType: "text/calendar", contentBase64: Buffer.from(ICS).toString("base64"), contentId: null, inline: false }],
    });
    const m = parseMime(raw);
    expect(decodeWords(m.headers.find((h) => h.name === "Subject")!.value)).toBe("Grüße");
    expect(m.mimeType).toBe("multipart/mixed");
    const s = summarise(m);
    expect(s.text).toBe("hello ü");
    expect(s.html).toBe("<p>hello</p>");
    expect(s.attachments[0]!.contentBase64).toBe(Buffer.from(ICS).toString("base64"));
  });
});
