'use client';

import { useMsal, useIsAuthenticated } from '@azure/msal-react';
import { useMsalConfig } from '@/components/msal-provider';
import { IPublicClientApplication } from '@azure/msal-browser';

interface UseMsalSafeReturn {
  isConfigured: boolean;
  isAuthenticated: boolean;
  instance: IPublicClientApplication | null;
}

/**
 * Safe wrapper for MSAL hooks that handles the case when MSAL isn't configured
 */
export function useMsalSafe(): UseMsalSafeReturn {
  const { isConfigured } = useMsalConfig();

  // These hooks will work because MsalProvider is always present
  // (either with real MSAL or as a pass-through)
  // But we need to be inside the MsalReactProvider for them to work properly
  if (!isConfigured) {
    return {
      isConfigured: false,
      isAuthenticated: false,
      instance: null,
    };
  }

  // When configured, the hooks are safe to use
  // eslint-disable-next-line react-hooks/rules-of-hooks
  const { instance } = useMsal();
  // eslint-disable-next-line react-hooks/rules-of-hooks
  const isAuthenticated = useIsAuthenticated();

  return {
    isConfigured: true,
    isAuthenticated,
    instance,
  };
}
