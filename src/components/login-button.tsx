"use client";

import { useMsal, useIsAuthenticated } from "@azure/msal-react";
import { createLoginRequest } from "@/lib/msal-config";
import { Button } from "@/components/ui/button";
import { useMsalConfig } from "@/components/msal-provider";
import { LogIn, LogOut, User } from "lucide-react";

interface LoginButtonProps {
  scopes?: string[];
}

export function LoginButton({ scopes }: LoginButtonProps) {
  const { isConfigured } = useMsalConfig();

  // If MSAL is not configured, show a placeholder or nothing
  if (!isConfigured) {
    return (
      <Button disabled className="gap-2 opacity-50">
        <LogIn className="size-4" />
        Sign in with Microsoft
      </Button>
    );
  }

  return <LoginButtonInner scopes={scopes} />;
}

function LoginButtonInner({ scopes }: LoginButtonProps) {
  const { instance, accounts } = useMsal();
  const isAuthenticated = useIsAuthenticated();

  const handleLogin = async () => {
    try {
      const loginRequest = createLoginRequest(scopes);
      await instance.loginPopup(loginRequest);
    } catch (error) {
      console.error("Login failed:", error);
    }
  };

  const handleLogout = async () => {
    try {
      await instance.logoutPopup({
        postLogoutRedirectUri: window.location.origin,
        mainWindowRedirectUri: window.location.origin,
      });
    } catch (error) {
      console.error("Logout failed:", error);
    }
  };

  if (isAuthenticated && accounts.length > 0) {
    const account = accounts[0];
    return (
      <div className="flex items-center gap-3">
        <div className="flex items-center gap-2 text-sm text-muted-foreground">
          <User className="size-4" />
          <span className="hidden sm:inline">{account.name || account.username}</span>
        </div>
        <Button variant="outline" size="sm" onClick={handleLogout}>
          <LogOut className="size-4 mr-2" />
          Sign Out
        </Button>
      </div>
    );
  }

  return (
    <Button onClick={handleLogin} className="gap-2">
      <LogIn className="size-4" />
      Sign in with Microsoft
    </Button>
  );
}
