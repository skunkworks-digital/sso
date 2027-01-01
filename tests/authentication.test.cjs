const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const { setImmediate } = require('node:timers/promises');
const vm = require('node:vm');

const main = fs.readFileSync('main.js', 'utf8');
const retryMessage = 'Authentication could not be completed. Please retry.';
const signedInMessage = 'Signed in to Microsoft. Application access is separately authorised.';

class AuthButton extends EventTarget {
  disabled = true;

  click() {
    if (!this.disabled) this.dispatchEvent(new Event('click'));
  }
}

function loadPage({ accounts = [], handleRedirect = async () => null,
  login = async () => {}, clientAvailable = true } = {}) {
  const signIn = new AuthButton();
  const signOut = new AuthButton();
  const status = { textContent: '' };
  const elements = { 'sign-in': signIn, 'sign-out': signOut, 'auth-status': status };
  const calls = {
    getAllAccounts: 0,
    setActiveAccount: [],
    loginRedirect: [],
    logoutRedirect: []
  };

  class PublicClientApplication {
    constructor() {
      if (!clientAvailable) throw new Error('Authentication client unavailable');
    }

    handleRedirectPromise() {
      return handleRedirect();
    }

    getAllAccounts() {
      calls.getAllAccounts++;
      return accounts;
    }

    setActiveAccount(account) {
      calls.setActiveAccount.push(account);
    }

    getActiveAccount() {
      return calls.setActiveAccount.at(-1);
    }

    async loginRedirect({ scopes, prompt }) {
      calls.loginRedirect.push({ scopes: Array.from(scopes), prompt });
      return login();
    }

    async logoutRedirect({ account }) {
      calls.logoutRedirect.push(account);
    }
  }

  vm.runInNewContext(main, {
    document: { getElementById: (id) => elements[id] },
    msal: { PublicClientApplication },
    msalConfig: {}
  });

  return { signIn, signOut, status, calls };
}

test('a failed redirect enables an explicit sign-in retry without restoring a cached account', async () => {
  let rejectRedirect;
  const redirect = new Promise((_, reject) => { rejectRedirect = reject; });
  const { signIn, signOut, status, calls } = loadPage({
    accounts: [{ homeAccountId: 'cached' }],
    handleRedirect: () => redirect
  });

  assert.equal(signIn.disabled, true);
  assert.equal(signOut.disabled, true);
  signIn.click();
  assert.deepEqual(calls.loginRedirect, []);

  rejectRedirect(new Error('Raw redirect failure'));
  await setImmediate();

  assert.equal(status.textContent, retryMessage);
  assert.equal(signIn.disabled, false);
  assert.equal(signOut.disabled, true);
  assert.equal(calls.getAllAccounts, 0);
  assert.deepEqual(calls.setActiveAccount, []);
  assert.deepEqual(calls.loginRedirect, []);

  signIn.click();
  signOut.click();
  assert.deepEqual(calls.loginRedirect, [{ scopes: ['openid', 'profile'], prompt: 'select_account' }]);
  assert.deepEqual(calls.logoutRedirect, []);
});

test('a failed retry leaves sign-in available for another attempt', async () => {
  const { signIn, status, calls } = loadPage({
    handleRedirect: async () => { throw new Error('Raw redirect failure'); },
    login: async () => { throw new Error('Raw login failure'); }
  });
  await setImmediate();

  signIn.click();
  await setImmediate();
  assert.equal(calls.loginRedirect.length, 1);
  assert.equal(status.textContent, retryMessage);
  assert.equal(signIn.disabled, false);

  signIn.click();
  assert.equal(calls.loginRedirect.length, 2);
});

test('a successful redirect selects the returned account ahead of a cached account', async () => {
  const account = { homeAccountId: 'redirect' };
  const { signIn, signOut, status, calls } = loadPage({
    accounts: [{ homeAccountId: 'cached' }],
    handleRedirect: async () => ({ account })
  });
  await setImmediate();

  assert.equal(status.textContent, signedInMessage);
  assert.equal(signIn.disabled, false);
  assert.equal(signOut.disabled, false);
  assert.deepEqual(calls.setActiveAccount, [account]);
  signOut.click();
  assert.deepEqual(calls.logoutRedirect, [account]);
});

test('a normal page load restores a cached account only when exactly one is present', async () => {
  const first = { homeAccountId: 'first' };
  const second = { homeAccountId: 'second' };

  for (const [accounts, selected] of [[[], []], [[first], [first]], [[first, second], []]]) {
    const { signIn, signOut, status, calls } = loadPage({ accounts });
    await setImmediate();

    assert.equal(signIn.disabled, false);
    assert.equal(signOut.disabled, selected.length === 0);
    assert.equal(status.textContent, selected.length ? signedInMessage : 'Sign in to continue.');
    assert.deepEqual(calls.setActiveAccount, selected);
    assert.deepEqual(calls.loginRedirect, []);
  }
});

test('an unavailable authentication client leaves both controls disabled and asks for a reload', async () => {
  const { signIn, signOut, status } = loadPage({ clientAvailable: false });
  await setImmediate();

  assert.equal(signIn.disabled, true);
  assert.equal(signOut.disabled, true);
  assert.equal(status.textContent, 'Authentication could not be started. Reload the page to try again.');
});
