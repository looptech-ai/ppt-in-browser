/**
 * Microsoft Graph OAuth token management using MSAL
 * Uses client credentials flow for app-only authentication
 */

import {
  ConfidentialClientApplication,
  Configuration,
  AuthenticationResult,
} from '@azure/msal-node';
import type { MsalConfig, TokenResponse } from './types.js';

// Module-level cache for the MSAL client and token
let msalClient: ConfidentialClientApplication | null = null;
let cachedToken: AuthenticationResult | null = null;

/**
 * Get MSAL configuration from environment variables
 */
function getMsalConfig(): MsalConfig {
  const clientId = process.env.AZURE_CLIENT_ID;
  const clientSecret = process.env.AZURE_CLIENT_SECRET;
  const tenantId = process.env.AZURE_TENANT_ID;

  if (!clientId || !clientSecret || !tenantId) {
    throw new Error(
      'Missing required Azure AD configuration. ' +
        'Please set AZURE_CLIENT_ID, AZURE_CLIENT_SECRET, and AZURE_TENANT_ID environment variables.'
    );
  }

  return {
    clientId,
    clientSecret,
    tenantId,
    scopes: ['https://graph.microsoft.com/.default'],
  };
}

/**
 * Initialize the MSAL confidential client application
 */
function initializeMsalClient(): ConfidentialClientApplication {
  if (msalClient) {
    return msalClient;
  }

  const config = getMsalConfig();

  const msalConfiguration: Configuration = {
    auth: {
      clientId: config.clientId,
      clientSecret: config.clientSecret,
      authority: `https://login.microsoftonline.com/${config.tenantId}`,
    },
    system: {
      loggerOptions: {
        loggerCallback: (_level, message, containsPii) => {
          if (!containsPii && process.env.NODE_ENV === 'development') {
            console.log(`[MSAL] ${message}`);
          }
        },
        piiLoggingEnabled: false,
        logLevel: 3, // Info
      },
    },
  };

  msalClient = new ConfidentialClientApplication(msalConfiguration);
  return msalClient;
}

/**
 * Check if the cached token is still valid (with 5 minute buffer)
 */
function isTokenValid(): boolean {
  if (!cachedToken || !cachedToken.expiresOn) {
    return false;
  }

  const now = new Date();
  const expiresOn = new Date(cachedToken.expiresOn);
  const bufferMs = 5 * 60 * 1000; // 5 minutes buffer

  return expiresOn.getTime() - now.getTime() > bufferMs;
}

/**
 * Get an access token for Microsoft Graph API
 * Uses cached token if still valid, otherwise acquires a new one
 */
export async function getAccessToken(): Promise<TokenResponse> {
  // Return cached token if still valid
  if (cachedToken && isTokenValid()) {
    return {
      accessToken: cachedToken.accessToken,
      expiresOn: cachedToken.expiresOn!,
      tokenType: cachedToken.tokenType,
    };
  }

  const client = initializeMsalClient();
  const config = getMsalConfig();

  try {
    const result = await client.acquireTokenByClientCredential({
      scopes: config.scopes,
    });

    if (!result) {
      throw new Error('Failed to acquire token: No result returned');
    }

    cachedToken = result;

    return {
      accessToken: result.accessToken,
      expiresOn: result.expiresOn!,
      tokenType: result.tokenType,
    };
  } catch (error) {
    // Clear cached token on error
    cachedToken = null;

    if (error instanceof Error) {
      throw new Error(`Failed to acquire access token: ${error.message}`);
    }
    throw new Error('Failed to acquire access token: Unknown error');
  }
}

/**
 * Force refresh the access token
 * Clears the cache and acquires a new token
 */
export async function refreshToken(): Promise<TokenResponse> {
  // Clear the cached token to force a new acquisition
  cachedToken = null;
  return getAccessToken();
}

/**
 * Clear all cached authentication state
 * Useful for handling auth errors or logout scenarios
 */
export function clearAuthCache(): void {
  cachedToken = null;
  msalClient = null;
}
