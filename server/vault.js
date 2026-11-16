// Secure credential store backed by the OS keychain (Windows Credential Manager,
// macOS Keychain, Linux Secret Service) via @napi-rs/keyring. Lets accounts.json
// hold no plaintext password — the secret lives encrypted in the OS vault and is
// fetched at connect time.
import { Entry } from '@napi-rs/keyring';

// Keyring "service" namespace; the account name is the per-entry key.
const SERVICE = process.env.IMAP_VAULT_SERVICE || 'imap-mail';

// The code of an error a keyring call threw: its `code`, else its `name`, else 'Error'. Never its message (a message can carry
// text from the platform's store), and never a throw of its own: a thrown string, null or an object with a throwing getter
// all give 'Error'.
function errorCodeOf(e) {
  try {
    for (const value of [e?.code, e?.name]) {
      if (typeof value === 'string' && value !== '') return value;
    }
  } catch (_) { /* a getter that throws: fall through */ }
  return 'Error';
}

export class CredentialVault {
  // `Entry` and `service` default to the real keyring and its service name. Only vault.test.mjs passes others (a stand-in Entry
  // class), so that no test reaches a keyring.
  constructor({ Entry: EntryClass = Entry, service = SERVICE } = {}) {
    this._Entry = EntryClass;
    this._service = service;
  }

  _entryFor(accountName) {
    return new this._Entry(this._service, accountName);
  }

  // Store (or overwrite) a password for an account.
  set(accountName, password) {
    if (!password) throw new Error('Password must be a non-empty string.');
    this._entryFor(accountName).setPassword(password);
  }

  // Return the stored password, or null if none is set. Null is also what a keyring that could not answer gives, as it always has:
  // callers that must tell the two apart use lookup().
  get(accountName) {
    try {
      return this._entryFor(accountName).getPassword();
    } catch (_) {
      // keyring throws when no entry exists for this service/account.
      return null;
    }
  }

  has(accountName) {
    return this.get(accountName) !== null;
  }

  // What the keyring says about an account's password, as exactly one of
  //   { state: 'present' }               the keyring answered with a password;
  //   { state: 'absent' }                the keyring answered with no entry (null or nothing back, no throw);
  //   { state: 'error', code: <string> } anything else: the keyring or the Entry threw, or the answer was neither a string nor
  //                                      nothing; `code` is the error's code or name, never its message.
  // It never throws, and never returns or logs the secret. Caveat for callers: on Linux a null can also come from the kernel
  // keyutils store while the Secret Service is down, so 'absent' is what the binding answered, not proof the Secret Service
  // holds no entry (mail-assistant's bin/lib/keyring.mjs checks the Secret Service for that).
  lookup(accountName) {
    try {
      const secret = this._entryFor(accountName).getPassword();
      if (typeof secret === 'string') return { state: 'present' };
      if (secret === null || secret === undefined) return { state: 'absent' };
      return { state: 'error', code: 'UnexpectedAnswer' };
    } catch (e) {
      return { state: 'error', code: errorCodeOf(e) };
    }
  }

  // Remove a stored password. Returns true if one was deleted.
  delete(accountName) {
    try {
      return this._entryFor(accountName).deletePassword();
    } catch (_) {
      return false;
    }
  }
}
