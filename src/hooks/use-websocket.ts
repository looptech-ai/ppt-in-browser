'use client';

import { useCallback, useEffect, useRef, useState } from 'react';
import { WS_URL, CONNECTION_STATES, type ConnectionState } from '@/lib/constants';

interface WebSocketMessage {
  type: string;
  payload?: unknown;
  error?: string;
  timestamp?: number;
}

interface UseWebSocketOptions {
  url?: string;
  reconnectAttempts?: number;
  reconnectInterval?: number;
  onOpen?: () => void;
  onClose?: () => void;
  onError?: (error: Event) => void;
  onMessage?: (message: WebSocketMessage) => void;
}

interface UseWebSocketReturn {
  connected: boolean;
  connectionState: ConnectionState;
  send: (message: WebSocketMessage) => void;
  error: string | null;
  reconnect: () => void;
}

export function useWebSocket(options: UseWebSocketOptions = {}): UseWebSocketReturn {
  const {
    url = WS_URL,
    reconnectAttempts = 5,
    reconnectInterval = 3000,
    onOpen,
    onClose,
    onError,
    onMessage,
  } = options;

  const [connectionState, setConnectionState] = useState<ConnectionState>(CONNECTION_STATES.DISCONNECTED);
  const [error, setError] = useState<string | null>(null);

  const wsRef = useRef<WebSocket | null>(null);
  const reconnectCountRef = useRef(0);
  const reconnectTimeoutRef = useRef<NodeJS.Timeout | null>(null);
  const isUnmountedRef = useRef(false);

  // Store callbacks in refs to avoid dependency issues
  const onOpenRef = useRef(onOpen);
  const onCloseRef = useRef(onClose);
  const onErrorRef = useRef(onError);
  const onMessageRef = useRef(onMessage);

  // Update refs when callbacks change
  useEffect(() => {
    onOpenRef.current = onOpen;
    onCloseRef.current = onClose;
    onErrorRef.current = onError;
    onMessageRef.current = onMessage;
  }, [onOpen, onClose, onError, onMessage]);

  const clearReconnectTimeout = useCallback(() => {
    if (reconnectTimeoutRef.current) {
      clearTimeout(reconnectTimeoutRef.current);
      reconnectTimeoutRef.current = null;
    }
  }, []);

  const send = useCallback((message: WebSocketMessage) => {
    if (wsRef.current?.readyState === WebSocket.OPEN) {
      wsRef.current.send(JSON.stringify({
        ...message,
        timestamp: Date.now(),
      }));
    } else {
      console.warn('WebSocket is not connected. Message not sent.');
    }
  }, []);

  // Connection effect
  useEffect(() => {
    isUnmountedRef.current = false;

    const connect = () => {
      if (isUnmountedRef.current) return;

      // Close existing connection
      if (wsRef.current) {
        wsRef.current.close();
        wsRef.current = null;
      }

      setConnectionState(CONNECTION_STATES.CONNECTING);
      setError(null);

      try {
        const ws = new WebSocket(url);

        ws.onopen = () => {
          if (isUnmountedRef.current) {
            ws.close();
            return;
          }
          setConnectionState(CONNECTION_STATES.CONNECTED);
          setError(null);
          reconnectCountRef.current = 0;
          onOpenRef.current?.();
        };

        ws.onclose = () => {
          if (isUnmountedRef.current) return;

          setConnectionState(CONNECTION_STATES.DISCONNECTED);
          onCloseRef.current?.();

          // Auto-reconnect logic
          if (reconnectCountRef.current < reconnectAttempts) {
            reconnectCountRef.current += 1;
            reconnectTimeoutRef.current = setTimeout(() => {
              if (!isUnmountedRef.current) {
                connect();
              }
            }, reconnectInterval);
          }
        };

        ws.onerror = (event) => {
          if (isUnmountedRef.current) return;

          setConnectionState(CONNECTION_STATES.ERROR);
          setError('WebSocket connection error');
          onErrorRef.current?.(event);
        };

        ws.onmessage = (event) => {
          if (isUnmountedRef.current) return;

          try {
            const message = JSON.parse(event.data) as WebSocketMessage;
            onMessageRef.current?.(message);
          } catch {
            console.error('Failed to parse WebSocket message:', event.data);
          }
        };

        wsRef.current = ws;
      } catch (err) {
        setConnectionState(CONNECTION_STATES.ERROR);
        setError(err instanceof Error ? err.message : 'Failed to connect');
      }
    };

    connect();

    return () => {
      isUnmountedRef.current = true;
      clearReconnectTimeout();
      if (wsRef.current) {
        wsRef.current.close();
        wsRef.current = null;
      }
    };
  }, [url, reconnectAttempts, reconnectInterval, clearReconnectTimeout]);

  const reconnect = useCallback(() => {
    clearReconnectTimeout();
    reconnectCountRef.current = 0;

    // Close existing connection and trigger reconnect
    if (wsRef.current) {
      wsRef.current.close();
    }
  }, [clearReconnectTimeout]);

  return {
    connected: connectionState === CONNECTION_STATES.CONNECTED,
    connectionState,
    send,
    error,
    reconnect,
  };
}
