import { Configuration, LogLevel } from "@azure/msal-browser";

export interface SlideViewConfig {
  clientId: string;
  tenantId?: string; // defaults to "common" for multi-tenant
  redirectUri?: string;
  scopes?: string[];
}

export function createMsalConfig(config: SlideViewConfig): Configuration {
  const redirectUri = config.redirectUri || (typeof window !== "undefined" ? window.location.origin : "");
  const authority = `https://login.microsoftonline.com/${config.tenantId || "common"}`;

  return {
    auth: {
      clientId: config.clientId,
      authority,
      redirectUri,
      postLogoutRedirectUri: redirectUri,
    },
    cache: {
      cacheLocation: "sessionStorage",
    },
    system: {
      loggerOptions: {
        loggerCallback: (level, message, containsPii) => {
          if (containsPii) return;
          switch (level) {
            case LogLevel.Error:
              console.error(message);
              break;
            case LogLevel.Warning:
              console.warn(message);
              break;
          }
        },
        logLevel: LogLevel.Warning,
      },
    },
  };
}

export function createLoginRequest(scopes?: string[]) {
  return {
    scopes: scopes || ["User.Read", "Files.Read", "Files.Read.All"],
  };
}

export const graphConfig = {
  graphMeEndpoint: "https://graph.microsoft.com/v1.0/me",
  graphFilesEndpoint: "https://graph.microsoft.com/v1.0/me/drive/root/children",
};
