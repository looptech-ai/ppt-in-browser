"use client";

import { MsalProvider as MsalReactProvider } from "@azure/msal-react";
import {
  PublicClientApplication,
  EventType,
  EventMessage,
  AuthenticationResult,
  type IPublicClientApplication
} from "@azure/msal-browser";
import { createMsalConfig } from "@/lib/msal-config";
import { createContext, ReactNode, useContext, useEffect, useState } from "react";

interface MsalContextValue {
  isConfigured: boolean;
  msalInstance: IPublicClientApplication | null;
  clientId: string | null;
}

const MsalContext = createContext<MsalContextValue>({
  isConfigured: false,
  msalInstance: null,
  clientId: null,
});

export function useMsalConfig() {
  return useContext(MsalContext);
}

interface MsalProviderProps {
  children: ReactNode;
  clientId: string;
  tenantId?: string;
}

/**
 * MsalProvider - Wrap your app with this provider to enable Microsoft authentication
 *
 * @param clientId - Azure AD Application (client) ID - REQUIRED
 * @param tenantId - Azure AD tenant ID (defaults to "common" for multi-tenant)
 */
export function MsalProvider({ children, clientId, tenantId = 'common' }: MsalProviderProps) {
  const [msalInstance, setMsalInstance] = useState<PublicClientApplication | null>(null);
  const [isInitialized, setIsInitialized] = useState(false);

  useEffect(() => {
    if (!clientId) {
      console.error('SlideView: clientId is required');
      setIsInitialized(true);
      return;
    }

    const initializeMsal = async () => {
      try {
        const msalConfig = createMsalConfig({
          clientId,
          tenantId,
        });
        const instance = new PublicClientApplication(msalConfig);

        await instance.initialize();

        const accounts = instance.getAllAccounts();
        if (accounts.length > 0) {
          instance.setActiveAccount(accounts[0]);
        }

        instance.addEventCallback((event: EventMessage) => {
          if (event.eventType === EventType.LOGIN_SUCCESS && event.payload) {
            const payload = event.payload as AuthenticationResult;
            instance.setActiveAccount(payload.account);
          }
        });

        setMsalInstance(instance);
      } catch (error) {
        console.error('MSAL init failed:', error);
      }
      setIsInitialized(true);
    };

    initializeMsal();
  }, [clientId, tenantId]);

  if (!isInitialized) {
    return null;
  }

  if (!msalInstance) {
    return <>{children}</>;
  }

  return (
    <MsalContext.Provider value={{ isConfigured: true, msalInstance, clientId }}>
      <MsalReactProvider instance={msalInstance}>
        {children}
      </MsalReactProvider>
    </MsalContext.Provider>
  );
}
