/**
 * The control plane's "next sign-in" setting: which account the next
 * authorize request signs in as, when the request itself doesn't say (no
 * `login_hint`). One-shot: the provider's authorize handler `take`s it.
 * Not part of the store dump; a reset clears it.
 */

import type { Account, Directory } from "./store.ts";

export class NextSignIn {
  readonly #directory: Directory;
  /** Held by provider and subject, which a rename doesn't change. */
  #pending: { provider: string; subject: string } | null = null;

  constructor(directory: Directory) {
    this.#directory = directory;
  }

  /** Sets the account by key, or clears with null. */
  set(key: string | null): void {
    if (key === null) {
      this.#pending = null;
      return;
    }
    const account = this.#directory.getAccount(key);
    if (!account) throw new Error(`unknown account ${key}`);
    this.#pending = { provider: account.provider, subject: account.subject };
  }

  /** The pending account, without consuming it. */
  peek(): Account | undefined {
    return this.#pending === null ? undefined : this.#directory.findBySubject(this.#pending.provider, this.#pending.subject);
  }

  /** Consumes the pending account if it belongs to `provider`. */
  take(provider: string): Account | undefined {
    const account = this.peek();
    if (!account || account.provider !== provider) return undefined;
    this.#pending = null;
    return account;
  }

  clear(): void {
    this.#pending = null;
  }
}
