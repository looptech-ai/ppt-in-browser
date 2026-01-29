'use client';

import { useState, useEffect } from 'react';
import { useSearchParams } from 'next/navigation';
import { MsalProvider } from '@/components/msal-provider';
import { PptxViewerWithAuth } from '@/components/pptx-viewer-with-auth';
import { Key } from 'lucide-react';
import { Button } from '@/components/ui/button';
import { Input } from '@/components/ui/input';

const STORAGE_KEY = 'slideview_client_id';

function getStoredClientId(): string | null {
  if (typeof window === 'undefined') return null;
  return localStorage.getItem(STORAGE_KEY);
}

function storeClientId(clientId: string) {
  if (typeof window === 'undefined') return;
  localStorage.setItem(STORAGE_KEY, clientId);
}

export function DemoViewer() {
  const searchParams = useSearchParams();
  const [clientId, setClientId] = useState<string | null>(null);
  const [inputValue, setInputValue] = useState('');
  const [isLoading, setIsLoading] = useState(true);

  useEffect(() => {
    // Priority: 1. URL param, 2. localStorage, 3. env var
    const urlClientId = searchParams.get('clientId');
    const storedClientId = getStoredClientId();
    const envClientId = process.env.NEXT_PUBLIC_AZURE_CLIENT_ID;

    const resolvedClientId = urlClientId || storedClientId || envClientId || null;

    if (resolvedClientId) {
      setClientId(resolvedClientId);
      // Store for future use (unless it came from env)
      if (urlClientId && urlClientId !== storedClientId) {
        storeClientId(urlClientId);
      }
    }
    setIsLoading(false);
  }, [searchParams]);

  const handleSaveClientId = () => {
    const trimmed = inputValue.trim();
    if (trimmed) {
      storeClientId(trimmed);
      setClientId(trimmed);
    }
  };

  if (isLoading) {
    return null;
  }

  // No client ID - show setup form (for demo purposes only)
  if (!clientId) {
    return (
      <div className="flex-1 flex flex-col items-center justify-center p-8 text-center">
        <div className="inline-flex items-center justify-center size-16 rounded-full bg-cyan-500/10 border border-cyan-500/20 mb-4">
          <Key className="size-8 text-cyan-400" />
        </div>
        <h2 className="text-lg font-medium text-zinc-200 mb-2">
          Demo Setup
        </h2>
        <p className="text-sm text-zinc-500 max-w-md mb-2">
          Enter your Azure AD Application ID, or pass it via URL:
        </p>
        <code className="text-xs text-cyan-400 bg-zinc-800 px-2 py-1 rounded mb-6">
          ?clientId=your-client-id
        </code>

        <div className="w-full max-w-sm space-y-3">
          <Input
            type="text"
            placeholder="xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx"
            value={inputValue}
            onChange={(e) => setInputValue(e.target.value)}
            onKeyDown={(e) => e.key === 'Enter' && handleSaveClientId()}
            className="bg-zinc-900/50 border-zinc-700 text-zinc-100 placeholder:text-zinc-600 focus-visible:border-cyan-500 text-center font-mono text-sm"
          />
          <Button
            onClick={handleSaveClientId}
            disabled={!inputValue.trim()}
            className="w-full bg-gradient-to-r from-cyan-600 to-blue-600 hover:from-cyan-500 hover:to-blue-500 text-white"
          >
            Save
          </Button>
        </div>
      </div>
    );
  }

  // Have client ID - wrap viewer in MsalProvider
  return (
    <MsalProvider clientId={clientId}>
      <PptxViewerWithAuth className="flex-1" />
    </MsalProvider>
  );
}
