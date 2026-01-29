'use client';

import { useState, useRef } from 'react';
import { Loader2, Wifi, WifiOff, FileText, Link, Upload } from 'lucide-react';
import { Button } from '@/components/ui/button';
import { Input } from '@/components/ui/input';
import { cn } from '@/lib/utils';
import { CONNECTION_STATES, type ConnectionState } from '@/lib/constants';
import { isSharePointUrl } from '@/lib/sharepoint-utils';

interface FilePickerProps {
  onLoadFile: (fileId: string) => void;
  onFileUpload?: (file: File) => void;
  connectionState: ConnectionState;
  isLoading?: boolean;
  className?: string;
}

export function FilePicker({
  onLoadFile,
  onFileUpload,
  connectionState,
  isLoading = false,
  className,
}: FilePickerProps) {
  const [fileId, setFileId] = useState('');
  const fileInputRef = useRef<HTMLInputElement>(null);

  const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file && onFileUpload) {
      onFileUpload(file);
    }
  };

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    const input = fileId.trim();
    if (!input) return;

    // SharePoint URLs work without WebSocket connection
    const isSharePoint = isSharePointUrl(input);
    if (isSharePoint || connectionState === CONNECTION_STATES.CONNECTED) {
      onLoadFile(input);
    }
  };

  const isConnected = connectionState === CONNECTION_STATES.CONNECTED;
  const isConnecting = connectionState === CONNECTION_STATES.CONNECTING;
  const inputIsSharePointUrl = isSharePointUrl(fileId.trim());
  // Can submit if it's a SharePoint URL (no WS needed) or if connected
  const canSubmit = fileId.trim() && (inputIsSharePointUrl || isConnected) && !isLoading;

  return (
    <div className={cn('w-full max-w-md', className)}>
      {/* Connection Status Indicator */}
      <div className="mb-4 flex items-center gap-2">
        <div
          className={cn(
            'flex items-center gap-2 rounded-full px-3 py-1.5 text-xs font-medium transition-colors',
            {
              'bg-emerald-500/10 text-emerald-400': isConnected,
              'bg-amber-500/10 text-amber-400': isConnecting,
              'bg-red-500/10 text-red-400': connectionState === CONNECTION_STATES.ERROR,
              'bg-zinc-500/10 text-zinc-400': connectionState === CONNECTION_STATES.DISCONNECTED,
            }
          )}
        >
          {isConnected ? (
            <>
              <Wifi className="size-3" />
              <span>Connected</span>
            </>
          ) : isConnecting ? (
            <>
              <Loader2 className="size-3 animate-spin" />
              <span>Connecting...</span>
            </>
          ) : connectionState === CONNECTION_STATES.ERROR ? (
            <>
              <WifiOff className="size-3" />
              <span>Connection Error</span>
            </>
          ) : (
            <>
              <WifiOff className="size-3" />
              <span>Disconnected</span>
            </>
          )}
        </div>
      </div>

      {/* File Input Form */}
      <form onSubmit={handleSubmit} className="space-y-4">
        <div className="space-y-2">
          <label
            htmlFor="file-id"
            className="text-sm font-medium text-zinc-300"
          >
            SharePoint URL or File ID
          </label>
          <div className="relative">
            {inputIsSharePointUrl ? (
              <Link className="absolute left-3 top-1/2 size-4 -translate-y-1/2 text-cyan-500" />
            ) : (
              <FileText className="absolute left-3 top-1/2 size-4 -translate-y-1/2 text-zinc-500" />
            )}
            <Input
              id="file-id"
              type="text"
              placeholder="Paste SharePoint link or enter file ID..."
              value={fileId}
              onChange={(e) => setFileId(e.target.value)}
              disabled={isLoading}
              className="pl-10 bg-zinc-900/50 border-zinc-700 text-zinc-100 placeholder:text-zinc-500 focus-visible:border-cyan-500 focus-visible:ring-cyan-500/20"
            />
          </div>
          <p className="text-xs text-zinc-500">
            {inputIsSharePointUrl
              ? 'SharePoint link detected - no server connection needed'
              : 'Paste a SharePoint share link or enter a OneDrive file ID'}
          </p>
        </div>

        <Button
          type="submit"
          disabled={!canSubmit}
          className="w-full bg-gradient-to-r from-cyan-600 to-blue-600 hover:from-cyan-500 hover:to-blue-500 text-white font-medium shadow-lg shadow-cyan-500/20 disabled:opacity-50 disabled:cursor-not-allowed"
        >
          {isLoading ? (
            <>
              <Loader2 className="size-4 animate-spin" />
              Loading Presentation...
            </>
          ) : (
            'Load Presentation'
          )}
        </Button>
      </form>

      {/* File Upload Option */}
      {onFileUpload && (
        <>
          <div className="relative my-4">
            <div className="absolute inset-0 flex items-center">
              <span className="w-full border-t border-zinc-700" />
            </div>
            <div className="relative flex justify-center text-xs">
              <span className="bg-zinc-900 px-2 text-zinc-500">or upload a file</span>
            </div>
          </div>

          <input
            ref={fileInputRef}
            type="file"
            accept=".pptx,.ppt"
            onChange={handleFileChange}
            className="hidden"
          />

          <Button
            type="button"
            variant="outline"
            disabled={isLoading}
            onClick={() => fileInputRef.current?.click()}
            className="w-full border-zinc-700 bg-zinc-800/50 hover:bg-zinc-700/50 text-zinc-300"
          >
            <Upload className="size-4 mr-2" />
            Upload PowerPoint File
          </Button>
          <p className="text-xs text-zinc-500 mt-2 text-center">
            Download from SharePoint and upload here
          </p>
        </>
      )}
    </div>
  );
}
