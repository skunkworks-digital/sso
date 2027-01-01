(() => {
  const status = document.getElementById("auth-status");
  const signIn = document.getElementById("sign-in");
  const signOut = document.getElementById("sign-out");
  const fail = () => { status.textContent = "Authentication could not be completed. Please retry."; };
  async function start() {
    const client = new msal.PublicClientApplication(msalConfig);
    const response = await client.handleRedirectPromise();
    const accounts = client.getAllAccounts();
    const account = response?.account || (accounts.length === 1 ? accounts[0] : null);
    if (account) client.setActiveAccount(account);
    status.textContent = account ? "Signed in to Microsoft. Application access is separately authorised." : "Sign in to continue.";
    signIn.disabled = false;
    signOut.disabled = !account;
    signIn.addEventListener("click", () => client.loginRedirect({scopes:["openid","profile"],prompt:"select_account"}).catch(fail));
    signOut.addEventListener("click", () => client.logoutRedirect({account:client.getActiveAccount()}).catch(fail));
  }
  start().catch(fail);
})();
