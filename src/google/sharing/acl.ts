/**
 * ACL rules per calendar and what they give each account.
 *
 * A rule has a scope (`user` with an address, `domain` with a domain, or
 * `default`: everyone) and a role. Its id is Google's: `user:<address>`,
 * `domain:<domain>`, `default`. The calendar's owner always has `owner`
 * through a rule that isn't stored (Google lists it, `user:<owner>`).
 *
 * A grantee's role on a calendar is the best of the rules that match it.
 * A rule changed while `sharing_propagation_delay` (a grant or upgrade) or
 * `revocation_lag` (a downgrade) is on carries `pending`: until it settles,
 * access checks see the role the rule gave before the change (`none` for a
 * new rule), while the ACL API shows the new one. A rule deleted under
 * `revocation_lag` stays as a `deleted` tombstone that only access checks
 * see; once it settles it is removed and the store's `onRemoved` hook runs.
 */

import type { ModuleContext } from "../../core/module.ts";
import { accountRef, type Account } from "../../core/store.ts";
import type { CalendarRecord, CalendarRole } from "../calendar/index.ts";

/** ACL roles, weakest first. `writerWithoutPrivateAccess` writes, but sees others' private events as busy time only. */
export const ACL_ROLES = ["none", "freeBusyReader", "reader", "writerWithoutPrivateAccess", "writer", "owner"] as const;
export type AclRole = (typeof ACL_ROLES)[number];

const RANK: Record<AclRole, number> = { none: 0, freeBusyReader: 1, reader: 2, writerWithoutPrivateAccess: 3, writer: 4, owner: 5 };

export const SCOPE_TYPES = ["user", "domain", "default"] as const;
export type ScopeType = (typeof SCOPE_TYPES)[number];

/** True when `a` grants more than `b`. */
export function grantsMore(a: AclRole, b: AclRole): boolean {
  return RANK[a] > RANK[b];
}

export function isAclRole(v: unknown): v is AclRole {
  return typeof v === "string" && (ACL_ROLES as readonly string[]).includes(v);
}

/** The role the Calendar module's access check works with: writes need `writer`. */
export function calendarRole(role: AclRole): CalendarRole | null {
  if (role === "none") return null;
  return role === "writerWithoutPrivateAccess" ? "writer" : role;
}

/** True when the role sees other people's private events in full. */
export function seesPrivate(role: AclRole): boolean {
  return role === "writer" || role === "owner";
}

export function ruleId(type: ScopeType, value: string | null): string {
  return type === "default" ? "default" : `${type}:${value}`;
}

export interface PendingChange {
  /** What access checks see until the change propagates. */
  role: AclRole;
  /** Fake-clock instant it propagates at, or null. */
  untilMs: number | null;
  /** Access checks that still see `role`, or null. */
  callsLeft: number | null;
}

export interface StoredRule {
  id: string;
  type: ScopeType;
  /** Lowercased address or domain; null for `default`. */
  value: string | null;
  role: AclRole;
  /** Bumped on every write (etags). */
  rev: number;
  pending?: PendingChange;
  /** Deleted under `revocation_lag`: invisible to the ACL API, still granting `pending.role`. */
  deleted?: true;
}

interface SharingState {
  /** Calendar key -> rule id -> rule. */
  rules: Record<string, Record<string, StoredRule>>;
  rev: number;
}

export interface Delay {
  ms?: number;
  calls?: number;
}

export interface AclStore {
  /** The calendar's rules as the ACL API shows them, in insertion order (not the owner's, no tombstones). */
  rules(calendar: CalendarRecord): StoredRule[];
  rule(calendar: CalendarRecord, id: string): StoredRule | undefined;
  /** Stores a new rule (replacing a tombstone); `delay` makes it pending. */
  insert(calendar: CalendarRecord, type: ScopeType, value: string | null, role: AclRole, delay?: Delay): StoredRule;
  /** Changes a rule's role; `delay` keeps its current effect until it settles. */
  setRole(calendar: CalendarRecord, rule: StoredRule, role: AclRole, delay?: Delay): StoredRule;
  /** Deletes a rule; `delay` keeps its current effect, as a tombstone, until it settles. */
  remove(calendar: CalendarRecord, id: string, delay?: Delay): void;
  /**
   * The viewer's role on the calendar: `owner` for its owner, else the best
   * matching rule's effect. `consume` counts this as an access check against
   * pending `{calls}` changes (the Calendar module's checks do; peeks don't).
   */
  roleOf(viewer: Account, calendar: CalendarRecord, consume: boolean): AclRole;
  /** The highest rev so far (list etags). */
  rev(): number;
}

function domainOf(address: string): string {
  return address.slice(address.lastIndexOf("@") + 1);
}

function matches(rule: StoredRule, viewer: Account): boolean {
  if (rule.type === "default") return true;
  const addresses = [viewer.address, ...viewer.aliases];
  if (rule.type === "user") return addresses.includes(rule.value!);
  return addresses.some((a) => domainOf(a) === rule.value);
}

export interface AclStoreOptions {
  /** Runs when a lagged deletion settles and its tombstone is removed. */
  onRemoved?: (calendarKey: string) => void;
}

export function createAclStore(ctx: ModuleContext, options: AclStoreOptions = {}): AclStore {
  const slot = ctx.state<SharingState>("state", { init: () => ({ rules: {}, rev: 0 }) });

  const pendingFor = (from: AclRole, delay: Delay | undefined): PendingChange | undefined => {
    if (!delay) return undefined;
    return {
      role: from,
      untilMs: delay.ms === undefined ? null : ctx.clock.now() + delay.ms,
      callsLeft: delay.calls === undefined ? null : delay.calls,
    };
  };

  /** The rule's effect now, settling a change whose delay has passed. */
  const effect = (calendarKey: string, rule: StoredRule, consume: boolean): AclRole => {
    const p = rule.pending;
    if (!p) return rule.role;
    const timeDone = p.untilMs === null || ctx.clock.now() >= p.untilMs;
    const callsDone = p.callsLeft === null || p.callsLeft <= 0;
    if (timeDone && callsDone) {
      delete rule.pending;
      if (rule.deleted) {
        const rules = slot.get().rules[calendarKey];
        if (rules?.[rule.id] === rule) delete rules[rule.id];
        options.onRemoved?.(calendarKey);
      }
      return rule.role;
    }
    if (consume && p.callsLeft !== null && p.callsLeft > 0) p.callsLeft--;
    return p.role;
  };

  const bump = (): number => ++slot.get().rev;
  const stored = (calendar: CalendarRecord): StoredRule[] => Object.values(slot.get().rules[calendar.key] ?? {});

  return {
    rules(calendar) {
      return stored(calendar).filter((r) => !r.deleted);
    },

    rule(calendar, id) {
      const rules = slot.get().rules[calendar.key];
      const rule = rules && Object.hasOwn(rules, id) ? rules[id] : undefined;
      return rule?.deleted ? undefined : rule;
    },

    insert(calendar, type, value, role, delay) {
      const rule: StoredRule = { id: ruleId(type, value), type, value, role, rev: bump() };
      const tombstone = slot.get().rules[calendar.key]?.[rule.id];
      const pending = pendingFor(tombstone ? effect(calendar.key, tombstone, false) : "none", delay);
      if (pending) rule.pending = pending;
      (slot.get().rules[calendar.key] ??= {})[rule.id] = rule;
      return rule;
    },

    setRole(calendar, rule, role, delay) {
      const pending = pendingFor(effect(calendar.key, rule, false), delay);
      rule.role = role;
      rule.rev = bump();
      if (pending) rule.pending = pending;
      else delete rule.pending;
      return rule;
    },

    remove(calendar, id, delay) {
      const rules = slot.get().rules[calendar.key];
      const rule = rules?.[id];
      if (!rules || !rule) return;
      const pending = pendingFor(effect(calendar.key, rule, false), delay);
      if (pending && pending.role !== "none") {
        rules[id] = { ...rule, role: "none", rev: bump(), pending, deleted: true };
      } else {
        delete rules[id];
        bump();
      }
    },

    roleOf(viewer, calendar, consume) {
      if (calendar.ownerRef === accountRef(viewer)) return "owner";
      let best: AclRole = "none";
      for (const rule of stored(calendar)) {
        if (!matches(rule, viewer)) continue;
        const role = effect(calendar.key, rule, consume);
        if (RANK[role] > RANK[best]) best = role;
      }
      return best;
    },

    rev() {
      return slot.get().rev;
    },
  };
}
