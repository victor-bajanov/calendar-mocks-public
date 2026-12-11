/**
 * Calendar sharing as Exchange models it: per mailbox, a "My Organization"
 * entry (the tenant default, `freeBusyRead` out of the box), an "Anonymous"
 * entry (`none`), and one entry per user the owner shared with. One shared
 * service per fake (`graphSharing(ctx)`), so a later module (attendees,
 * delegation) asks the same rules.
 *
 * What a principal holds on another mailbox's calendar:
 * - their own: `owner`;
 * - else the owner's entry for them (matched by account, else by address or
 *   alias), which overrides the default either way;
 * - else, both work accounts of one tenant: the My Organization role;
 * - else `none` (no organisation relationship or federation is modelled, so
 *   another tenant or a personal account sees nothing unless named).
 *
 * The service registers an access rule on the Graph calendar store, so
 * reads and writes of another mailbox's events follow the role (`read` and
 * up read, `write` and the delegate roles write), and a read view that
 * masks private items for a reader without private access (`private.ts`).
 *
 * It also keeps the calendars a mailbox has added to its own list (a shared
 * calendar the recipient accepted): Outlook keeps that link, and the
 * `canEdit` it shows, after the owner removes the permission, which is why
 * a client must confirm a listed calendar against the owner's.
 *
 * A user entry created or raised with a `Delay` (quirk
 * `sharing_propagation_delay`) shows its new role in the permission list at
 * once, but the grantee keeps what they held before until `ms` of fake time
 * have passed and/or `calls` access checks have counted. Lowering a role or
 * removing an entry is immediate, and settles any pending raise.
 */

import type { ModuleContext } from "../../core/module.ts";
import { accountRef, type Account } from "../../core/store.ts";
import { MICROSOFT_PROVIDER } from "../entra/constants.ts";
import { identityOf } from "../entra/identity.ts";
import { graphCalendars } from "../graph-calendar/store.ts";
import { GraphInputError } from "../graph-calendar/wire.ts";
import { maskPrivate } from "./private.ts";
import { canRead, canWrite, DEFAULT_ENTRY_ROLES, INSIDE_ROLES, isRole, outranks, seesPrivate, type Holding, type Role } from "./roles.ts";

export const SHARING_KEY = "graph-sharing";

/** Exchange's fixed ids for the two default entries ("Default", "Anonymous" in base64). */
export const ORGANIZATION_ID = "RGVmYXVsdA==";
export const ANONYMOUS_ID = "QW5vbnltb3Vz";
export const ORGANIZATION_NAME = "My Organization";
export const ANONYMOUS_NAME = "Anonymous";

export interface UserEntry {
  id: string;
  /** Lower-case. */
  address: string;
  name: string;
  /** The grantee's account, when the address named one. */
  ref: string | null;
  inside: boolean;
  role: Role;
  /** A raise not yet visible to the grantee: they hold `role` until it settles. */
  pending?: PendingRaise;
}

/** How long a raise takes to reach the grantee: fake time and/or access checks. */
export interface Delay {
  ms?: number;
  calls?: number;
}

interface PendingRaise {
  role: Holding;
  /** Fake-clock instant it settles at, or null (no time part). */
  untilMs: number | null;
  /** Access checks still to count, or null (no count part). */
  callsLeft: number | null;
}

interface CalendarSharing {
  organization: Role;
  anonymous: Role;
  users: UserEntry[];
}

export interface CalendarLink {
  /** The owner's accountRef. */
  owner: string;
  /** The grantee's role on it when they last saw it change. */
  role: Holding;
}

interface SharingState {
  calendars: Record<string, CalendarSharing>;
  /** mailbox ref -> calendars it added. */
  links: Record<string, CalendarLink[]>;
}

/** A permission as the wire shows it. */
export interface PermissionView {
  id: string;
  isRemovable: boolean;
  isInsideOrganization: boolean;
  role: Role;
  allowedRoles: Role[];
  emailAddress: { name: string; address?: string };
}

/** Asked only when a change raises what the grantee holds; its answer delays the raise. */
export type DelayFor = () => Delay | undefined;

export interface GraphSharing {
  /**
   * What `principal` holds on `owner`'s calendar. `consume` counts this as an
   * access check against a pending raise's `calls` (access checks do; views don't).
   */
  holding(principal: Account, owner: Account, consume?: boolean): Holding;
  /** Every entry of `owner`'s calendar, in Graph's order. */
  permissions(owner: Account): PermissionView[];
  permission(owner: Account, id: string): PermissionView | undefined;
  /** Adds a user's entry; throws `GraphInputError` (400) when Graph refuses it. */
  create(owner: Account, address: string, role: Role, delay?: DelayFor): PermissionView;
  /** Sets an entry's role; undefined when no such entry. */
  setRole(owner: Account, id: string, role: Role, delay?: DelayFor): PermissionView | undefined;
  /** Removes a user's entry; false when no such entry. Throws for a fixed one. */
  remove(owner: Account, id: string): boolean;
  /** Adds `owner`'s calendar to `mailbox`'s list (an accepted share). */
  addLink(mailbox: Account, owner: Account): void;
  links(mailbox: Account): CalendarLink[];
}

const isWork = (ctx: ModuleContext, a: Account) => !identityOf(ctx.directory, a).msa;

function createService(ctx: ModuleContext): GraphSharing {
  const slot = ctx.state<SharingState>("state", { init: () => ({ calendars: {}, links: {} }) });
  const dir = ctx.directory;

  const peek = (owner: Account): CalendarSharing | undefined => slot.get().calendars[accountRef(owner)];
  const sharing = (owner: Account): CalendarSharing =>
    (slot.get().calendars[accountRef(owner)] ??= { organization: "freeBusyRead", anonymous: "none", users: [] });

  const sameTenant = (a: Account, b: Account) =>
    isWork(ctx, a) && isWork(ctx, b) && identityOf(dir, a).tid.toLowerCase() === identityOf(dir, b).tid.toLowerCase();

  const matches = (entry: UserEntry, who: Account) =>
    entry.ref === accountRef(who) || entry.address === who.address.toLowerCase() || who.aliases.includes(entry.address);

  const entryFor = (owner: Account, who: Account) => peek(owner)?.users.find((u) => matches(u, who));

  /** What the grantee holds through `entry` now, settling a raise whose delay has passed. */
  const effect = (entry: UserEntry, consume: boolean): Holding => {
    const p = entry.pending;
    if (!p) return entry.role;
    const timeDone = p.untilMs === null || ctx.clock.now() >= p.untilMs;
    const callsDone = p.callsLeft === null || p.callsLeft <= 0;
    if (timeDone && callsDone) {
      delete entry.pending;
      return entry.role;
    }
    if (consume && p.callsLeft !== null && p.callsLeft > 0) p.callsLeft--;
    return p.role;
  };

  /** The pending raise from `from` to `to`, when it is one and the delay asks for it. */
  const raise = (from: Holding, to: Role, delay: DelayFor | undefined): PendingRaise | undefined => {
    if (!delay || !outranks(to, from)) return undefined;
    const d = delay();
    if (!d) return undefined;
    return { role: from, untilMs: d.ms === undefined ? null : ctx.clock.now() + d.ms, callsLeft: d.calls === undefined ? null : d.calls };
  };

  const view = (owner: Account, s: CalendarSharing): PermissionView[] => {
    const out: PermissionView[] = [];
    if (isWork(ctx, owner)) {
      const fixed = (id: string, name: string, role: Role, inside: boolean): PermissionView => ({
        id,
        isRemovable: false,
        isInsideOrganization: inside,
        role,
        allowedRoles: [...DEFAULT_ENTRY_ROLES],
        emailAddress: { name },
      });
      out.push(fixed(ORGANIZATION_ID, ORGANIZATION_NAME, s.organization, true), fixed(ANONYMOUS_ID, ANONYMOUS_NAME, s.anonymous, false));
    }
    for (const u of s.users) {
      out.push({
        id: u.id,
        isRemovable: true,
        isInsideOrganization: u.inside,
        role: u.role,
        allowedRoles: [...(u.inside ? INSIDE_ROLES : DEFAULT_ENTRY_ROLES)],
        emailAddress: { name: u.name, address: u.address },
      });
    }
    return out;
  };

  const blank = (): CalendarSharing => ({ organization: "freeBusyRead", anonymous: "none", users: [] });

  /** Tells the grantee's added links about a role change. */
  const touchLinks = (owner: Account, entry: UserEntry) => {
    if (!entry.ref) return;
    for (const link of slot.get().links[entry.ref] ?? []) if (link.owner === accountRef(owner)) link.role = entry.role;
  };

  const service: GraphSharing = {
    holding(principal, owner, consume = false) {
      if (accountRef(principal) === accountRef(owner)) return "owner";
      const entry = entryFor(owner, principal);
      if (entry) return effect(entry, consume);
      if (sameTenant(principal, owner)) return peek(owner)?.organization ?? "freeBusyRead";
      return "none";
    },

    permissions: (owner) => view(owner, peek(owner) ?? blank()),
    permission: (owner, id) => service.permissions(owner).find((p) => p.id === id),

    create(owner, rawAddress, role, delay) {
      const address = rawAddress.trim().toLowerCase();
      if (address === owner.address.toLowerCase() || owner.aliases.includes(address)) {
        throw new GraphInputError("ErrorInvalidParameter", "A calendar can't be shared with its owner.");
      }
      const grantee = dir.findAccount(MICROSOFT_PROVIDER, address);
      const s = sharing(owner);
      if (s.users.some((u) => u.address === address || (grantee !== undefined && u.ref === accountRef(grantee)))) {
        throw new GraphInputError("ErrorInvalidParameter", `A permission for ${address} already exists.`);
      }
      const inside = grantee !== undefined && sameTenant(owner, grantee);
      if (!(inside ? INSIDE_ROLES : DEFAULT_ENTRY_ROLES).includes(role)) {
        throw new GraphInputError("ErrorInvalidParameter", `The role ${role} can't be given to ${address}.`);
      }
      const entry: UserEntry = {
        id: btoa(`ExchangePublishedUser.${address}`),
        address: grantee ? grantee.address.toLowerCase() : address,
        name: grantee?.displayName ?? address,
        ref: grantee ? accountRef(grantee) : null,
        inside,
        role,
      };
      // Before the entry, the grantee held the organisation default (inside) or nothing.
      const pending = raise(inside ? s.organization : "none", role, delay);
      if (pending) entry.pending = pending;
      s.users.push(entry);
      touchLinks(owner, entry);
      return service.permission(owner, entry.id)!;
    },

    setRole(owner, id, role, delay) {
      const current = service.permission(owner, id);
      if (!current) return undefined;
      if (!current.allowedRoles.includes(role)) {
        throw new GraphInputError("ErrorInvalidParameter", `The role ${role} isn't one of this permission's allowedRoles.`);
      }
      const s = sharing(owner);
      if (id === ORGANIZATION_ID) s.organization = role;
      else if (id === ANONYMOUS_ID) s.anonymous = role;
      else {
        const entry = s.users.find((u) => u.id === id)!;
        const pending = raise(effect(entry, false), role, delay);
        entry.role = role;
        if (pending) entry.pending = pending;
        else delete entry.pending;
        touchLinks(owner, entry);
      }
      return service.permission(owner, id);
    },

    remove(owner, id) {
      const current = service.permission(owner, id);
      if (!current) return false;
      if (!current.isRemovable) throw new GraphInputError("ErrorInvalidParameter", "This permission can't be removed.");
      const s = sharing(owner);
      s.users = s.users.filter((u) => u.id !== id);
      return true;
    },

    addLink(mailbox, owner) {
      const list = (slot.get().links[accountRef(mailbox)] ??= []);
      const ref = accountRef(owner);
      const role = service.holding(mailbox, owner);
      const existing = list.find((l) => l.owner === ref);
      if (existing) existing.role = role;
      else list.push({ owner: ref, role });
    },
    links: (mailbox) => (slot.get().links[accountRef(mailbox)] ?? []).map((l) => ({ ...l })),
  };

  graphCalendars(ctx).addAccessRule(({ principal, owner, need }) => {
    const h = service.holding(principal, owner, true);
    return need === "read" ? canRead(h) : canWrite(h);
  });
  // A private item reads as its time and free/busy only, unless the reader may see private items.
  graphCalendars(ctx).addReadView(({ principal, owner, event }) =>
    event.sensitivity === "private" && !seesPrivate(service.holding(principal, owner)) ? maskPrivate(event) : event,
  );

  return service;
}

/** The fake's calendar sharing (created on first use). */
export function graphSharing(ctx: ModuleContext): GraphSharing {
  return ctx.shared(SHARING_KEY, createService);
}

export { isRole };
