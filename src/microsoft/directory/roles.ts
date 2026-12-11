/**
 * Graph `calendarRoleType` values and what each lets another mailbox do.
 * A role is the sharing a calendar's owner set for someone, either on a
 * user's own entry or on the "My Organization" entry everyone else in the
 * tenant falls back to.
 */

export const ROLES = [
  "none",
  "freeBusyRead",
  "limitedRead",
  "read",
  "write",
  "delegateWithoutPrivateEventAccess",
  "delegateWithPrivateEventAccess",
] as const;
export type Role = (typeof ROLES)[number];

/** The roles the fixed entries (My Organization, Anonymous) and outsiders can take. */
export const DEFAULT_ENTRY_ROLES: readonly Role[] = ["none", "freeBusyRead", "limitedRead", "read"];
/** The roles a user inside the owner's organisation can take. */
export const INSIDE_ROLES: readonly Role[] = ROLES;

/** What a principal holds on a calendar: a role, or "owner" for their own. */
export type Holding = Role | "owner";

const RANK: Record<Holding, number> = {
  none: 0,
  freeBusyRead: 1,
  limitedRead: 2,
  read: 3,
  write: 4,
  delegateWithoutPrivateEventAccess: 5,
  delegateWithPrivateEventAccess: 6,
  owner: 7,
};

/** Whether `a` gives more than `b`. */
export function outranks(a: Holding, b: Holding): boolean {
  return RANK[a] > RANK[b];
}

export function isRole(v: unknown): v is Role {
  return typeof v === "string" && (ROLES as readonly string[]).includes(v);
}

/** Reads the calendar's events (calendarView, events, GET calendar). */
export function canRead(h: Holding): boolean {
  return RANK[h] >= RANK.read;
}

/** Writes the calendar's events. */
export function canWrite(h: Holding): boolean {
  return RANK[h] >= RANK.write;
}

/** Sees private items in full. */
export function seesPrivate(h: Holding): boolean {
  return h === "owner" || h === "delegateWithPrivateEventAccess";
}

/** How much of the owner's schedule `getSchedule` shows. */
export type ScheduleLevel = "none" | "freeBusy" | "details";

export function scheduleLevel(h: Holding): ScheduleLevel {
  if (RANK[h] >= RANK.limitedRead) return "details";
  return h === "freeBusyRead" ? "freeBusy" : "none";
}
