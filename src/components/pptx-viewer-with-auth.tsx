'use client';

import { useCallback, useRef, useState } from 'react';
import { AlertCircle, Loader2, RefreshCw, Presentation, LogIn } from 'lucide-react';
import { useMsal, useIsAuthenticated } from '@azure/msal-react';
import { Button } from '@/components/ui/button';
import { Input } from '@/components/ui/input';
import { cn } from '@/lib/utils';
import { useWebSocket } from '@/hooks/use-websocket';
import {
  WS_MESSAGE_TYPES,
  VIEWER_STATES,
  type ViewerState,
  CONNECTION_STATES,
} from '@/lib/constants';
import { isSharePointUrl, extractFilename, extractTenantFromUrl } from '@/lib/sharepoint-utils';
import { fetchSharePointFile } from '@/lib/sharepoint-fetch';

interface PptxViewerWithAuthProps {
  className?: string;
}

interface FileReadyPayload {
  viewerUrl?: string;
  fileUrl?: string;
  fileName?: string;
}

type AuthState = 'checking' | 'needs_auth' | 'authenticated' | 'error';

export function PptxViewerWithAuth({ className }: PptxViewerWithAuthProps) {
  const [viewerState, setViewerState] = useState<ViewerState>(VIEWER_STATES.IDLE);
  const [authState, setAuthState] = useState<AuthState>('checking');
  const [viewerUrl, setViewerUrl] = useState<string | null>(null);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [fileName, setFileName] = useState<string | null>(null);
  const [inputUrl, setInputUrl] = useState('');
  const [pendingUrl, setPendingUrl] = useState<string | null>(null);

  // MSAL authentication
  const { instance: msalInstance } = useMsal();
  const isAuthenticated = useIsAuthenticated();

  const viewerStateRef = useRef(viewerState);

  const updateViewerState = useCallback((newState: ViewerState) => {
    viewerStateRef.current = newState;
    setViewerState(newState);
  }, []);

  // Handle WebSocket messages
  const handleMessage = useCallback((message: Record<string, unknown>) => {
    if (message.success === true) {
      const payload = message as FileReadyPayload;
      if (payload.viewerUrl) {
        setViewerUrl(payload.viewerUrl);
        updateViewerState(VIEWER_STATES.VIEWING);
        setErrorMessage(null);
      }
    } else if (message.success === false) {
      updateViewerState(VIEWER_STATES.ERROR);
      setErrorMessage((message.error as string) || 'Failed to load file');
      setViewerUrl(null);
    }
  }, [updateViewerState]);

  const { connectionState, send } = useWebSocket({
    onMessage: handleMessage,
  });

  // Fetch the file after authentication
  const fetchFile = useCallback(async (url: string) => {
    updateViewerState(VIEWER_STATES.LOADING);
    setErrorMessage(null);
    setViewerUrl(null);

    const name = extractFilename(url);
    setFileName(name || 'Loading...');

    try {
      // Fetch file using user's credentials
      const { data, filename, mimeType } = await fetchSharePointFile(url, msalInstance);
      setFileName(filename);

      // Convert ArrayBuffer to base64
      const bytes = new Uint8Array(data);
      let binary = '';
      for (let i = 0; i < bytes.byteLength; i++) {
        binary += String.fromCharCode(bytes[i]);
      }
      const base64 = btoa(binary);

      // Send to server for hosting
      send({
        type: WS_MESSAGE_TYPES.UPLOAD_FILE,
        payload: {
          filename,
          mimeType,
          data: base64,
        },
      });
    } catch (error) {
      console.error('Failed to fetch SharePoint file:', error);
      updateViewerState(VIEWER_STATES.ERROR);
      setErrorMessage(
        error instanceof Error ? error.message : 'Failed to fetch file from SharePoint'
      );
    }
  }, [msalInstance, send, updateViewerState]);

  // Handle loading a file - check auth first
  const handleLoadFile = useCallback(async () => {
    const url = inputUrl.trim();
    if (!url) return;

    if (!isSharePointUrl(url)) {
      setErrorMessage('Please enter a valid SharePoint or OneDrive URL');
      return;
    }

    // If already authenticated, just fetch the file
    if (isAuthenticated) {
      await fetchFile(url);
      return;
    }

    // Need to authenticate - store the URL and show auth prompt
    setPendingUrl(url);
    setAuthState('needs_auth');
    setFileName(extractFilename(url));
  }, [inputUrl, isAuthenticated, fetchFile]);

  // Handle sign-in for the specific tenant
  const handleSignIn = useCallback(async () => {
    if (!pendingUrl) return;

    setAuthState('checking');

    try {
      // Extract tenant hint from the URL
      const tenantHint = extractTenantFromUrl(pendingUrl);

      // Login with popup - let Microsoft redirect to the right tenant
      await msalInstance.loginPopup({
        scopes: ['Files.Read', 'Files.Read.All', 'Sites.Read.All'],
        // Provide tenant hint if we could extract it
        ...(tenantHint && {
          authority: `https://login.microsoftonline.com/${tenantHint}.onmicrosoft.com`,
        }),
      });

      setAuthState('authenticated');

      // Now fetch the file
      await fetchFile(pendingUrl);
      setPendingUrl(null);
    } catch (error) {
      console.error('Sign-in failed:', error);
      setAuthState('error');
      setErrorMessage(
        error instanceof Error ? error.message : 'Failed to sign in'
      );
    }
  }, [pendingUrl, msalInstance, fetchFile]);

  const handleRetry = useCallback(() => {
    updateViewerState(VIEWER_STATES.IDLE);
    setAuthState('checking');
    setErrorMessage(null);
    setViewerUrl(null);
    setFileName(null);
    setInputUrl('');
    setPendingUrl(null);
  }, [updateViewerState]);

  const isConnected = connectionState === CONNECTION_STATES.CONNECTED;
  const inputIsSharePointUrl = isSharePointUrl(inputUrl.trim());

  return (
    <div className={cn('flex flex-col h-full w-full', className)}>
      {/* Header */}
      <div className="flex items-center justify-between px-6 py-4 border-b border-zinc-800 bg-zinc-900/50 backdrop-blur-sm">
        <div className="flex items-center gap-3">
          <div className="flex items-center justify-center size-10 rounded-lg bg-gradient-to-br from-cyan-500/20 to-blue-500/20 border border-cyan-500/30">
            <Presentation className="size-5 text-cyan-400" />
          </div>
          <div>
            <h1 className="text-lg font-semibold text-zinc-100">PowerPoint Viewer</h1>
            {fileName && (
              <p className="text-sm text-zinc-400 truncate max-w-xs">{fileName}</p>
            )}
          </div>
        </div>

        <div className="flex items-center gap-3">
          {isAuthenticated && (
            <span className="text-xs text-emerald-400 bg-emerald-500/10 px-2 py-1 rounded-full">
              Signed in
            </span>
          )}
          {viewerState === VIEWER_STATES.VIEWING && (
            <Button
              variant="outline"
              size="sm"
              onClick={handleRetry}
              className="border-zinc-700 bg-zinc-800/50 hover:bg-zinc-700/50 text-zinc-300"
            >
              <RefreshCw className="size-4" />
              New File
            </Button>
          )}
        </div>
      </div>

      {/* Main Content */}
      <div className="flex-1 relative overflow-hidden">
        {/* Idle State - URL Input */}
        {viewerState === VIEWER_STATES.IDLE && authState !== 'needs_auth' && (
          <div className="absolute inset-0 flex flex-col items-center justify-center p-8">
            <div className="mb-8 text-center">
              <div className="inline-flex items-center justify-center size-20 rounded-2xl bg-gradient-to-br from-cyan-500/10 to-blue-500/10 border border-cyan-500/20 mb-4">
                <Presentation className="size-10 text-cyan-400" />
              </div>
              <h2 className="text-xl font-medium text-zinc-200 mb-2">
                View SharePoint Presentations
              </h2>
              <p className="text-sm text-zinc-500 max-w-sm">
                Paste a SharePoint or OneDrive link to view the presentation.
                {!isAuthenticated && " You'll be prompted to sign in when needed."}
              </p>
            </div>

            <div className="w-full max-w-lg space-y-4">
              {/* Connection Status */}
              <div className="flex justify-center">
                <div
                  className={cn(
                    'flex items-center gap-2 rounded-full px-3 py-1.5 text-xs font-medium',
                    isConnected
                      ? 'bg-emerald-500/10 text-emerald-400'
                      : 'bg-amber-500/10 text-amber-400'
                  )}
                >
                  <span className={cn('size-2 rounded-full', isConnected ? 'bg-emerald-400' : 'bg-amber-400')} />
                  {isConnected ? 'Server Connected' : 'Connecting...'}
                </div>
              </div>

              {/* URL Input */}
              <div className="space-y-2">
                <Input
                  type="text"
                  placeholder="Paste SharePoint or OneDrive link..."
                  value={inputUrl}
                  onChange={(e) => setInputUrl(e.target.value)}
                  onKeyDown={(e) => e.key === 'Enter' && handleLoadFile()}
                  className="bg-zinc-900/50 border-zinc-700 text-zinc-100 placeholder:text-zinc-500 focus-visible:border-cyan-500"
                />
                {inputIsSharePointUrl && (
                  <p className="text-xs text-cyan-400">
                    SharePoint link detected
                  </p>
                )}
              </div>

              <Button
                onClick={handleLoadFile}
                disabled={!inputUrl.trim() || !isConnected}
                className="w-full bg-gradient-to-r from-cyan-600 to-blue-600 hover:from-cyan-500 hover:to-blue-500 text-white font-medium"
              >
                View Presentation
              </Button>
            </div>
          </div>
        )}

        {/* Auth Needed State */}
        {viewerState === VIEWER_STATES.IDLE && authState === 'needs_auth' && (
          <div className="absolute inset-0 flex flex-col items-center justify-center p-8">
            <div className="inline-flex items-center justify-center size-16 rounded-full bg-blue-500/10 border border-blue-500/20 mb-4">
              <LogIn className="size-8 text-blue-400" />
            </div>
            <h2 className="text-lg font-medium text-zinc-200 mb-2">
              Sign in to Access This File
            </h2>
            <p className="text-sm text-zinc-500 text-center max-w-md mb-6">
              {fileName ? (
                <>Sign in with your Microsoft account to access <span className="text-zinc-300">{fileName}</span></>
              ) : (
                'Sign in with your Microsoft account to access this SharePoint file'
              )}
            </p>
            <div className="flex gap-3">
              <Button
                variant="outline"
                onClick={handleRetry}
                className="border-zinc-700 bg-zinc-800/50 hover:bg-zinc-700/50 text-zinc-300"
              >
                Cancel
              </Button>
              <Button
                onClick={handleSignIn}
                className="bg-gradient-to-r from-blue-600 to-cyan-600 hover:from-blue-500 hover:to-cyan-500 text-white"
              >
                <LogIn className="size-4 mr-2" />
                Sign in with Microsoft
              </Button>
            </div>
          </div>
        )}

        {/* Loading State */}
        {viewerState === VIEWER_STATES.LOADING && (
          <div className="absolute inset-0 flex flex-col items-center justify-center">
            <div className="relative">
              <div className="absolute inset-0 rounded-full bg-cyan-500/20 animate-ping" />
              <div className="relative flex items-center justify-center size-16 rounded-full bg-gradient-to-br from-cyan-500/20 to-blue-500/20 border border-cyan-500/30">
                <Loader2 className="size-8 text-cyan-400 animate-spin" />
              </div>
            </div>
            <p className="mt-6 text-sm font-medium text-zinc-300">
              Loading presentation...
            </p>
            <p className="mt-2 text-xs text-zinc-500">
              Fetching from SharePoint and preparing viewer
            </p>
          </div>
        )}

        {/* Viewing State */}
        {viewerState === VIEWER_STATES.VIEWING && viewerUrl && (
          <iframe
            src={viewerUrl}
            className="w-full h-full border-0 bg-zinc-950"
            title={fileName || 'PowerPoint Viewer'}
            allowFullScreen
          />
        )}

        {/* Error State */}
        {viewerState === VIEWER_STATES.ERROR && (
          <div className="absolute inset-0 flex flex-col items-center justify-center p-8">
            <div className="inline-flex items-center justify-center size-16 rounded-full bg-red-500/10 border border-red-500/20 mb-4">
              <AlertCircle className="size-8 text-red-400" />
            </div>
            <h2 className="text-lg font-medium text-zinc-200 mb-2">
              Failed to Load Presentation
            </h2>
            <p className="text-sm text-zinc-500 text-center max-w-md mb-6">
              {errorMessage}
            </p>
            <Button
              onClick={handleRetry}
              className="bg-gradient-to-r from-cyan-600 to-blue-600 hover:from-cyan-500 hover:to-blue-500 text-white"
            >
              Try Again
            </Button>
          </div>
        )}
      </div>
    </div>
  );
}
