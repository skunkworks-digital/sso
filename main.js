(() => {
  const status = document.getElementById("auth-status");
  const signIn = document.getElementById("sign-in");
  const signOut = document.getElementById("sign-out");
  const fail = () => { status.textContent = "Authentication could not be completed. Please retry."; };
  async function start() {
    const client = new msal.PublicClientApplication(msalConfig);
    signIn.addEventListener("click", () => client.loginRedirect({ scopes: ["openid", "profile"], prompt: "select_account" }).catch(fail));

    let response;
    try {
      response = await client.handleRedirectPromise();
    } catch {
      fail();
      signIn.disabled = false;
      return;
    }

    const accounts = client.getAllAccounts();
    const account = response?.account || (accounts.length === 1 ? accounts[0] : null);
    if (account) client.setActiveAccount(account);
    status.textContent = account ? "Signed in to Microsoft. Application access is separately authorised." : "Sign in to continue.";
    signIn.disabled = false;
    signOut.disabled = !account;
    signOut.addEventListener("click", () => client.logoutRedirect({account:client.getActiveAccount()}).catch(fail));
  }
  start().catch(() => {
    status.textContent = "Authentication could not be started. Reload the page to try again.";
  });
})();
