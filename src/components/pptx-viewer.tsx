'use client';

import { useCallback, useRef, useState } from 'react';
import { AlertCircle, Loader2, RefreshCw, Presentation } from 'lucide-react';
import { Button } from '@/components/ui/button';
import { cn } from '@/lib/utils';
import { useWebSocket } from '@/hooks/use-websocket';
import { FilePicker } from '@/components/file-picker';
import { LoginButton } from '@/components/login-button';
import {
  OFFICE_VIEWER_BASE_URL,
  WS_MESSAGE_TYPES,
  VIEWER_STATES,
  type ViewerState,
} from '@/lib/constants';
import {
  isSharePointUrl,
  extractFilename,
} from '@/lib/sharepoint-utils';
import { fetchSharePointFile, canAutoFetch } from '@/lib/sharepoint-fetch';

interface PptxViewerProps {
  className?: string;
}

interface FileReadyPayload {
  fileUrl: string;
  fileName?: string;
  fileSize?: number;
}

export function PptxViewer({ className }: PptxViewerProps) {
  const [viewerState, setViewerState] = useState<ViewerState>(VIEWER_STATES.IDLE);
  const [fileUrl, setFileUrl] = useState<string | null>(null);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [fileName, setFileName] = useState<string | null>(null);

  // Use ref to track current viewer state to avoid stale closure issues
  const viewerStateRef = useRef(viewerState);

  // Keep ref updated when state changes
  const updateViewerState = useCallback((newState: ViewerState) => {
    viewerStateRef.current = newState;
    setViewerState(newState);
  }, []);

  // Handle incoming WebSocket messages via callback
  const handleMessage = useCallback((message: { type: string; payload?: unknown; error?: string }) => {
    switch (message.type) {
      case WS_MESSAGE_TYPES.FILE_READY: {
        const payload = message.payload as FileReadyPayload;
        if (payload?.fileUrl) {
          setFileUrl(payload.fileUrl);
          setFileName(payload.fileName || null);
          updateViewerState(VIEWER_STATES.VIEWING);
          setErrorMessage(null);
        }
        break;
      }
      case WS_MESSAGE_TYPES.FILE_ERROR: {
        updateViewerState(VIEWER_STATES.ERROR);
        setErrorMessage(message.error || 'Failed to load file');
        setFileUrl(null);
        break;
      }
    }
  }, [updateViewerState]);

  // Handle WebSocket connection opened
  const handleOpen = useCallback(() => {
    // Reset error state when connection is established
    if (viewerStateRef.current === VIEWER_STATES.ERROR) {
      updateViewerState(VIEWER_STATES.IDLE);
      setErrorMessage(null);
    }
  }, [updateViewerState]);

  const { connectionState, send, error: wsError, reconnect } = useWebSocket({
    onOpen: handleOpen,
    onMessage: handleMessage,
  });

  const handleLoadFile = useCallback((fileIdOrUrl: string) => {
    updateViewerState(VIEWER_STATES.LOADING);
    setErrorMessage(null);
    setFileUrl(null);
    setFileName(null);

    // Check if this is a SharePoint/OneDrive share URL
    if (isSharePointUrl(fileIdOrUrl)) {
      // For SharePoint URLs, prompt user to download and upload
      // Direct embedding often fails due to enterprise restrictions
      const name = extractFilename(fileIdOrUrl);
      setFileName(name);
      updateViewerState(VIEWER_STATES.ERROR);
      setErrorMessage(
        'SharePoint files cannot be directly embedded due to security restrictions. ' +
        'Please download the file from SharePoint and use the "Upload PowerPoint File" button below.'
      );
      return;
    }

    // Otherwise, use WebSocket to fetch file by ID (requires Azure AD credentials on server)
    send({
      type: WS_MESSAGE_TYPES.REQUEST_FILE,
      payload: { fileId: fileIdOrUrl },
    });
  }, [send, updateViewerState]);

  // Handle file upload - send to server for temporary hosting
  const handleFileUpload = useCallback((file: File) => {
    updateViewerState(VIEWER_STATES.LOADING);
    setErrorMessage(null);
    setFileUrl(null);
    setFileName(file.name);

    // Read file as base64 and send to server
    const reader = new FileReader();
    reader.onload = () => {
      const base64 = reader.result as string;
      // Remove the data URL prefix to get just the base64 content
      const base64Content = base64.split(',')[1];

      send({
        type: WS_MESSAGE_TYPES.UPLOAD_FILE,
        payload: {
          filename: file.name,
          mimeType: file.type || 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
          data: base64Content,
        },
      });
    };
    reader.onerror = () => {
      updateViewerState(VIEWER_STATES.ERROR);
      setErrorMessage('Failed to read file');
    };
    reader.readAsDataURL(file);
  }, [send, updateViewerState]);

  const handleRetry = useCallback(() => {
    updateViewerState(VIEWER_STATES.IDLE);
    setErrorMessage(null);
    setFileUrl(null);
    setFileName(null);
  }, [updateViewerState]);

  // For SharePoint URLs, fileUrl is already an embed URL
  // For file IDs fetched via WebSocket, we need to wrap with Office viewer
  const embedUrl = fileUrl
    ? fileUrl.includes('sharepoint.com') || fileUrl.includes('officeapps.live.com')
      ? fileUrl // Already an embed URL
      : `${OFFICE_VIEWER_BASE_URL}${encodeURIComponent(fileUrl)}` // Wrap with Office viewer
    : null;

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

        {viewerState === VIEWER_STATES.VIEWING && (
          <Button
            variant="outline"
            size="sm"
            onClick={handleRetry}
            className="border-zinc-700 bg-zinc-800/50 hover:bg-zinc-700/50 text-zinc-300"
          >
            <RefreshCw className="size-4" />
            Load New File
          </Button>
        )}
      </div>

      {/* Main Content */}
      <div className="flex-1 relative overflow-hidden">
        {/* Idle State - Show File Picker */}
        {viewerState === VIEWER_STATES.IDLE && (
          <div className="absolute inset-0 flex flex-col items-center justify-center p-8">
            <div className="mb-8 text-center">
              <div className="inline-flex items-center justify-center size-20 rounded-2xl bg-gradient-to-br from-cyan-500/10 to-blue-500/10 border border-cyan-500/20 mb-4">
                <Presentation className="size-10 text-cyan-400" />
              </div>
              <h2 className="text-xl font-medium text-zinc-200 mb-2">
                Load a Presentation
              </h2>
              <p className="text-sm text-zinc-500 max-w-sm">
                Enter your file ID to view a PowerPoint presentation in the browser
              </p>
            </div>
            <FilePicker
              onLoadFile={handleLoadFile}
              onFileUpload={handleFileUpload}
              connectionState={connectionState}
              isLoading={false}
            />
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
              Fetching file from server
            </p>
          </div>
        )}

        {/* Viewing State - Show Iframe */}
        {viewerState === VIEWER_STATES.VIEWING && embedUrl && (
          <iframe
            src={embedUrl}
            className="w-full h-full border-0 bg-zinc-950"
            title={fileName || 'PowerPoint Viewer'}
            allowFullScreen
            sandbox="allow-scripts allow-same-origin allow-popups allow-forms"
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
            <p className="text-sm text-zinc-500 text-center max-w-sm mb-6">
              {errorMessage || 'An unexpected error occurred while loading the file.'}
            </p>
            <div className="flex gap-3">
              <Button
                variant="outline"
                onClick={handleRetry}
                className="border-zinc-700 bg-zinc-800/50 hover:bg-zinc-700/50 text-zinc-300"
              >
                Try Again
              </Button>
              {wsError && (
                <Button
                  onClick={reconnect}
                  className="bg-gradient-to-r from-cyan-600 to-blue-600 hover:from-cyan-500 hover:to-blue-500 text-white"
                >
                  Reconnect
                </Button>
              )}
            </div>
          </div>
        )}

        {/* WebSocket Error Overlay */}
        {wsError && viewerState !== VIEWER_STATES.ERROR && (
          <div className="absolute bottom-4 left-4 right-4 p-4 rounded-lg bg-red-500/10 border border-red-500/20 backdrop-blur-sm">
            <div className="flex items-center gap-3">
              <AlertCircle className="size-5 text-red-400 shrink-0" />
              <div className="flex-1 min-w-0">
                <p className="text-sm font-medium text-red-400">Connection Error</p>
                <p className="text-xs text-zinc-400 truncate">{wsError}</p>
              </div>
              <Button
                size="sm"
                onClick={reconnect}
                className="shrink-0 bg-red-500/20 hover:bg-red-500/30 text-red-400 border border-red-500/30"
              >
                Reconnect
              </Button>
            </div>
          </div>
        )}
      </div>
    </div>
  );
}
