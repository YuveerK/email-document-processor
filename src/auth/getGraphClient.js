const { Client } = require("@microsoft/microsoft-graph-client");
require("isomorphic-fetch");

async function getAuthenticatedGraphClient({ pca, log }) {
  const tokenCache = pca.getTokenCache();
  const accounts = await tokenCache.getAllAccounts();
  log("INFO", `AUTH     │ accounts in cache: ${accounts.length}`);

  const scopes = ["User.Read", "Mail.Read"];

  if (accounts.length > 0) {
    log(
      "INFO",
      `AUTH     │ trying silent token for: ${accounts[0].username || "cached account"}`,
    );

    try {
      const response = await pca.acquireTokenSilent({
        account: accounts[0],
        scopes,
      });

      log("INFO", "AUTH     │ silent token acquisition succeeded");
      return Client.init({
        authProvider: (done) => done(null, response.accessToken),
      });
    } catch (e) {
      log("WARN", `AUTH     │ silent token failed: ${e.message}`);
    }
  }

  log("INFO", "AUTH     │ using Device Code flow...");
  const response = await pca.acquireTokenByDeviceCode({
    deviceCodeCallback: (res) => log("INFO", `AUTH     │ ${res.message}`),
    scopes,
  });

  log("INFO", "AUTH     │ Device Code flow succeeded");
  return Client.init({
    authProvider: (done) => done(null, response.accessToken),
  });
}

module.exports = { getAuthenticatedGraphClient };
