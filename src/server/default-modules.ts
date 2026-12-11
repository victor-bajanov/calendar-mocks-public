/**
 * Ready-made module lists.
 *
 * - `DEFAULT_MODULES`: every provider module, Google then Microsoft, then
 *   `quirkProfiles` (the named quirk profiles). The standalone server
 *   (`npm run serve`) mounts these.
 * - `EXTRA_MODULES`: the optional non-calendar extras (SMTP2GO send,
 *   Turnstile siteverify).
 * - `ALL_MODULES`: both, defaults first (`npm run serve -- --extras`).
 *
 * Order follows each module's README: identity first (`googleOAuth`,
 * `entra`), then the calendar that owns the shared calendar data
 * (`googleCalendarData`, `graphCalendars`), then the modules that build on
 * it. Mount order is also interceptor order. Each module uses
 * its default options; a consumer that needs others (e.g. an Entra module
 * with extra Graph permissions) builds its own list from the named exports.
 */

import type { FakeModule } from "../core/module.ts";
import { smtp2go } from "../extras/smtp2go/index.ts";
import { turnstile } from "../extras/turnstile/index.ts";
import { quirkProfiles } from "../profiles/index.ts";
import { googleAttendees } from "../google/attendees/index.ts";
import { googleCalendar } from "../google/calendar/index.ts";
import { googleChannels } from "../google/channels/index.ts";
import { gmail } from "../google/gmail/index.ts";
import { googleOAuth } from "../google/oauth/index.ts";
import { googleSharing } from "../google/sharing/index.ts";
import { graphAttendees } from "../microsoft/attendees/index.ts";
import { graphDirectory } from "../microsoft/directory/index.ts";
import { entra } from "../microsoft/entra/index.ts";
import { graphCalendar } from "../microsoft/graph-calendar/index.ts";
import { graphMail } from "../microsoft/graph-mail/index.ts";
import { graphSubscriptions } from "../microsoft/subscriptions/index.ts";

export const DEFAULT_MODULES: readonly FakeModule[] = [
  googleOAuth,
  googleCalendar,
  googleChannels,
  gmail,
  googleSharing,
  googleAttendees,
  entra,
  graphCalendar,
  graphMail,
  graphSubscriptions,
  graphDirectory,
  graphAttendees,
  quirkProfiles,
];

export const EXTRA_MODULES: readonly FakeModule[] = [smtp2go, turnstile];

export const ALL_MODULES: readonly FakeModule[] = [...DEFAULT_MODULES, ...EXTRA_MODULES];
