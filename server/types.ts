/**
 * TypeScript types for the OneDrive proxy WebSocket server
 */

/**
 * WebSocket message types
 */
export interface PreviewRequest {
  action: 'preview';
  fileId: string;
}

export interface PreviewResponse {
  success: true;
  viewerUrl: string;
  expiresAt: number;
}

export interface ErrorResponse {
  success: false;
  error: string;
  code?: string;
}

export type WebSocketMessage = PreviewRequest;
export type WebSocketResponse = PreviewResponse | ErrorResponse;

/**
 * Temporary file storage
 */
export interface TempFile {
  id: string;
  data: ArrayBuffer;
  mimeType: string;
  filename: string;
  createdAt: number;
  expiresAt: number;
  accessCount: number;
  maxAccess: number;
}

/**
 * Microsoft Graph API types
 */
export interface GraphDriveItem {
  id: string;
  name: string;
  size: number;
  file?: {
    mimeType: string;
  };
  '@microsoft.graph.downloadUrl'?: string;
}

/**
 * OAuth token response
 */
export interface TokenResponse {
  accessToken: string;
  expiresOn: Date;
  tokenType: string;
}

/**
 * Server configuration
 */
export interface ServerConfig {
  port: number;
  wsPath: string;
  tempFileExpiry: number; // milliseconds
  maxTempFileAccess: number;
  corsOrigin: string;
}

/**
 * Microsoft auth configuration
 */
export interface MsalConfig {
  clientId: string;
  clientSecret: string;
  tenantId: string;
  scopes: string[];
}
