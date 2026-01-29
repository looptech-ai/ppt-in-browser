/**
 * WebSocket server that proxies OneDrive files for Microsoft's Office viewer
 *
 * Features:
 * - WebSocket endpoint for preview requests
 * - Temporary file storage with UUID-based URLs
 * - Auto-expiring files (5 minutes)
 * - One-time use file access
 * - CORS support for localhost:3000
 */

import express, { Request, Response, NextFunction } from 'express';
import { createServer } from 'http';
import { WebSocketServer, WebSocket } from 'ws';
import { randomUUID } from 'crypto';
import { fetchFileById, OneDriveError } from './onedrive.js';
import type {
  TempFile,
  WebSocketMessage,
  PreviewResponse,
  ErrorResponse,
  ServerConfig,
} from './types.js';

// Server configuration
const config: ServerConfig = {
  port: parseInt(process.env.SERVER_PORT || '3001', 10),
  wsPath: '/ws',
  tempFileExpiry: 5 * 60 * 1000, // 5 minutes
  maxTempFileAccess: 1, // One-time use
  corsOrigin: process.env.CORS_ORIGIN || 'http://localhost:3000',
};

// In-memory temporary file storage
const tempFiles = new Map<string, TempFile>();

// Cleanup expired files periodically
const CLEANUP_INTERVAL = 60 * 1000; // 1 minute
setInterval(() => {
  const now = Date.now();
  for (const [id, file] of tempFiles.entries()) {
    if (file.expiresAt < now) {
      tempFiles.delete(id);
      console.log(`[Cleanup] Removed expired file: ${id}`);
    }
  }
}, CLEANUP_INTERVAL);

// Initialize Express app
const app = express();

// CORS middleware
app.use((req: Request, res: Response, next: NextFunction) => {
  const origin = req.headers.origin;
  const corsOriginValue = config.corsOrigin;
  const allowedOrigins: string[] = Array.isArray(corsOriginValue)
    ? corsOriginValue
    : [corsOriginValue];

  if (origin && allowedOrigins.includes(origin)) {
    res.setHeader('Access-Control-Allow-Origin', origin);
  } else if (allowedOrigins.includes('*')) {
    res.setHeader('Access-Control-Allow-Origin', '*');
  }

  res.setHeader('Access-Control-Allow-Methods', 'GET, OPTIONS');
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type');

  if (req.method === 'OPTIONS') {
    res.status(204).end();
    return;
  }

  next();
});

// Health check endpoint
app.get('/health', (_req: Request, res: Response) => {
  res.json({ status: 'ok', timestamp: new Date().toISOString() });
});

// Serve temporary files
// Note: The Office viewer needs a publicly accessible URL, so in production
// you would need to expose this through a tunnel or deploy to a public server
app.get('/temp/:id.pptx', (req: Request<{ id: string }>, res: Response) => {
  const fileId = req.params.id;
  const file = tempFiles.get(fileId);

  if (!file) {
    res.status(404).json({ error: 'File not found or expired' });
    return;
  }

  // Check if file has expired
  if (file.expiresAt < Date.now()) {
    tempFiles.delete(fileId);
    res.status(410).json({ error: 'File has expired' });
    return;
  }

  // Check access count
  if (file.accessCount >= file.maxAccess) {
    tempFiles.delete(fileId);
    res.status(410).json({ error: 'File access limit reached' });
    return;
  }

  // Increment access count
  file.accessCount++;

  // Set headers for Office viewer compatibility
  res.setHeader('Content-Type', file.mimeType);
  res.setHeader('Content-Length', file.data.byteLength);
  res.setHeader(
    'Content-Disposition',
    `inline; filename="${encodeURIComponent(file.filename)}"`
  );

  // Allow Office viewer to access the file
  res.setHeader('Access-Control-Allow-Origin', '*');
  res.setHeader('Access-Control-Expose-Headers', 'Content-Length');

  // Send the file
  res.send(Buffer.from(file.data));

  // Remove file after successful access (one-time use)
  if (file.accessCount >= file.maxAccess) {
    // Keep file briefly to handle any retries from Office viewer
    setTimeout(() => {
      tempFiles.delete(fileId);
      console.log(`[Access] Removed file after access: ${fileId}`);
    }, 10000); // 10 second grace period
  }
});

// Create HTTP server
const server = createServer(app);

// Create WebSocket server
const wss = new WebSocketServer({
  server,
  path: config.wsPath,
});

/**
 * Handle WebSocket connections
 */
wss.on('connection', (ws: WebSocket) => {
  console.log('[WS] Client connected');

  ws.on('message', async (data: Buffer) => {
    let message: Record<string, unknown>;

    try {
      message = JSON.parse(data.toString()) as Record<string, unknown>;
    } catch {
      sendError(ws, 'Invalid JSON message');
      return;
    }

    // Handle both old format (action) and new format (type/payload)
    const action = message.action || message.type;
    const payload = message.payload as Record<string, unknown> | undefined;

    if (action === 'preview' || action === 'request_file') {
      const fileId = message.fileId || payload?.fileId;
      if (typeof fileId === 'string') {
        await handlePreviewRequest(ws, fileId);
      } else {
        sendError(ws, 'Missing fileId in request');
      }
    } else if (action === 'upload' || action === 'upload_file') {
      const uploadData = {
        filename: payload?.filename as string | undefined,
        mimeType: payload?.mimeType as string | undefined,
        data: payload?.data as string | undefined,
      };
      await handleUploadRequest(ws, uploadData);
    } else {
      sendError(ws, `Unknown action: ${action}`);
    }
  });

  ws.on('close', () => {
    console.log('[WS] Client disconnected');
  });

  ws.on('error', (error: Error) => {
    console.error('[WS] Error:', error.message);
  });
});

/**
 * Handle preview request
 */
async function handlePreviewRequest(
  ws: WebSocket,
  fileId: string
): Promise<void> {
  console.log(`[Preview] Requesting file: ${fileId}`);

  try {
    // Fetch file from OneDrive
    const { data, metadata } = await fetchFileById(fileId);

    // Generate a unique ID for the temporary file
    const tempId = randomUUID();

    // Determine MIME type
    const mimeType =
      metadata.file?.mimeType ||
      'application/vnd.openxmlformats-officedocument.presentationml.presentation';

    // Store the file temporarily
    const tempFile: TempFile = {
      id: tempId,
      data,
      mimeType,
      filename: metadata.name,
      createdAt: Date.now(),
      expiresAt: Date.now() + config.tempFileExpiry,
      accessCount: 0,
      maxAccess: config.maxTempFileAccess,
    };

    tempFiles.set(tempId, tempFile);
    console.log(`[Preview] Stored temp file: ${tempId} (${metadata.name})`);

    // Build the public URL for the file
    // Note: For Office Online viewer to work, this URL must be publicly accessible
    // In development, you'll need to use a tunnel like ngrok
    const publicHost =
      process.env.PUBLIC_HOST || `http://localhost:${config.port}`;
    const fileUrl = `${publicHost}/temp/${tempId}.pptx`;

    // Build the Office viewer URL
    const viewerUrl = `https://view.officeapps.live.com/op/embed.aspx?src=${encodeURIComponent(fileUrl)}`;

    const response: PreviewResponse = {
      success: true,
      viewerUrl,
      expiresAt: tempFile.expiresAt,
    };

    ws.send(JSON.stringify(response));
    console.log(`[Preview] Sent viewer URL for: ${metadata.name}`);
  } catch (error) {
    console.error('[Preview] Error:', error);

    if (error instanceof OneDriveError) {
      sendError(ws, error.message, error.code);
    } else {
      sendError(
        ws,
        error instanceof Error ? error.message : 'Unknown error occurred'
      );
    }
  }
}

/**
 * Handle file upload request - stores uploaded file and returns viewer URL
 */
async function handleUploadRequest(
  ws: WebSocket,
  uploadData: { filename?: string; mimeType?: string; data?: string }
): Promise<void> {
  const { filename, mimeType, data } = uploadData;

  if (!filename || !data) {
    sendError(ws, 'Missing filename or data in upload request');
    return;
  }

  console.log(`[Upload] Receiving file: ${filename}`);

  try {
    // Decode base64 data
    const buffer = Buffer.from(data, 'base64');

    // Generate a unique ID for the temporary file
    const tempId = randomUUID();

    // Store the file temporarily
    const tempFile: TempFile = {
      id: tempId,
      data: buffer,
      mimeType: mimeType || 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
      filename: filename,
      createdAt: Date.now(),
      expiresAt: Date.now() + config.tempFileExpiry,
      accessCount: 0,
      maxAccess: 5, // Allow multiple accesses for uploaded files (Office viewer may retry)
    };

    tempFiles.set(tempId, tempFile);
    console.log(`[Upload] Stored temp file: ${tempId} (${filename}, ${buffer.byteLength} bytes)`);

    // Build the public URL for the file
    const publicHost =
      process.env.PUBLIC_HOST || `http://localhost:${config.port}`;
    const fileUrl = `${publicHost}/temp/${tempId}.pptx`;

    // Build the Office viewer URL
    const viewerUrl = `https://view.officeapps.live.com/op/embed.aspx?src=${encodeURIComponent(fileUrl)}`;

    const response: PreviewResponse = {
      success: true,
      viewerUrl,
      expiresAt: tempFile.expiresAt,
    };

    ws.send(JSON.stringify(response));
    console.log(`[Upload] Sent viewer URL for: ${filename}`);
  } catch (error) {
    console.error('[Upload] Error:', error);
    sendError(
      ws,
      error instanceof Error ? error.message : 'Failed to process uploaded file'
    );
  }
}

/**
 * Send error response to WebSocket client
 */
function sendError(ws: WebSocket, message: string, code?: string): void {
  const response: ErrorResponse = {
    success: false,
    error: message,
    ...(code && { code }),
  };
  ws.send(JSON.stringify(response));
}

// Start the server
server.listen(config.port, () => {
  console.log(`
========================================
  OneDrive Proxy Server Started
========================================
  HTTP Server: http://localhost:${config.port}
  WebSocket:   ws://localhost:${config.port}${config.wsPath}
  Health:      http://localhost:${config.port}/health

  CORS Origin: ${config.corsOrigin}

  Note: For Office Online viewer to work,
  the server must be publicly accessible.
  Use ngrok or similar for development.
========================================
`);
});

// Graceful shutdown
process.on('SIGINT', () => {
  console.log('\n[Server] Shutting down...');
  wss.close();
  server.close(() => {
    console.log('[Server] Closed');
    process.exit(0);
  });
});

process.on('SIGTERM', () => {
  console.log('\n[Server] Received SIGTERM');
  wss.close();
  server.close(() => {
    process.exit(0);
  });
});
