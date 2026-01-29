/**
 * WebSocket server URL for PowerPoint file operations
 */
export const WS_URL = process.env.NEXT_PUBLIC_WS_URL || 'ws://localhost:3001/ws';

/**
 * Microsoft Office Online viewer base URL
 * Files must be publicly accessible for the viewer to work
 */
export const OFFICE_VIEWER_BASE_URL = 'https://view.officeapps.live.com/op/embed.aspx?src=';

/**
 * WebSocket message types
 */
export const WS_MESSAGE_TYPES = {
  REQUEST_FILE: 'request_file',
  UPLOAD_FILE: 'upload_file',
  FILE_READY: 'file_ready',
  FILE_ERROR: 'file_error',
  PING: 'ping',
  PONG: 'pong',
} as const;

/**
 * Connection states
 */
export const CONNECTION_STATES = {
  CONNECTING: 'connecting',
  CONNECTED: 'connected',
  DISCONNECTED: 'disconnected',
  ERROR: 'error',
} as const;

/**
 * Viewer states
 */
export const VIEWER_STATES = {
  IDLE: 'idle',
  LOADING: 'loading',
  VIEWING: 'viewing',
  ERROR: 'error',
} as const;

export type ConnectionState = typeof CONNECTION_STATES[keyof typeof CONNECTION_STATES];
export type ViewerState = typeof VIEWER_STATES[keyof typeof VIEWER_STATES];
export type WSMessageType = typeof WS_MESSAGE_TYPES[keyof typeof WS_MESSAGE_TYPES];
