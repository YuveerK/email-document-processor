const msal = require("@azure/msal-node");
const fs = require("fs");

function createMsalClient({ clientId, authority, cachePath, log }) {
  const cachePlugin = {
    beforeCacheAccess: async (cacheContext) => {
      log("DEBUG", `MSAL     │ beforeCacheAccess`);
      if (fs.existsSync(cachePath)) {
        const raw = fs.readFileSync(cachePath, "utf-8");
        cacheContext.tokenCache.deserialize(raw);
        log("DEBUG", `MSAL     │ cache loaded (${raw.length} chars)`);
      } else {
        log("DEBUG", `MSAL     │ cache not found (first run?)`);
      }
    },
    afterCacheAccess: async (cacheContext) => {
      log("DEBUG", `MSAL     │ afterCacheAccess`);
      if (cacheContext.cacheHasChanged) {
        const serialized = cacheContext.tokenCache.serialize();
        fs.writeFileSync(cachePath, serialized);
        log("INFO", `MSAL     │ cache updated (${serialized.length} chars)`);
      } else {
        log("DEBUG", `MSAL     │ cache unchanged`);
      }
    },
  };

  return new msal.PublicClientApplication({
    auth: { clientId, authority },
    cache: { cachePlugin },
  });
}

module.exports = { createMsalClient };
