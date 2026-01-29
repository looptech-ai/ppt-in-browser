/**
 * OneDrive client for fetching files using Microsoft Graph API
 */

import { getAccessToken } from './auth.js';
import type { GraphDriveItem } from './types.js';

const GRAPH_BASE_URL = 'https://graph.microsoft.com/v1.0';

/**
 * Custom error class for OneDrive operations
 */
export class OneDriveError extends Error {
  constructor(
    message: string,
    public readonly statusCode?: number,
    public readonly code?: string
  ) {
    super(message);
    this.name = 'OneDriveError';
  }
}

/**
 * Make an authenticated request to Microsoft Graph API
 */
async function graphRequest<T>(
  endpoint: string,
  options: RequestInit = {}
): Promise<T> {
  const token = await getAccessToken();

  const response = await fetch(`${GRAPH_BASE_URL}${endpoint}`, {
    ...options,
    headers: {
      Authorization: `Bearer ${token.accessToken}`,
      'Content-Type': 'application/json',
      ...options.headers,
    },
  });

  if (!response.ok) {
    const errorBody = await response.text();
    let errorMessage = `Graph API request failed: ${response.status} ${response.statusText}`;
    let errorCode: string | undefined;

    try {
      const errorJson = JSON.parse(errorBody);
      if (errorJson.error?.message) {
        errorMessage = errorJson.error.message;
        errorCode = errorJson.error.code;
      }
    } catch {
      // Use default error message if parsing fails
    }

    throw new OneDriveError(errorMessage, response.status, errorCode);
  }

  // Handle empty responses
  const contentType = response.headers.get('content-type');
  if (contentType?.includes('application/json')) {
    return response.json() as Promise<T>;
  }

  return response.arrayBuffer() as unknown as T;
}

/**
 * Get file metadata from OneDrive by file ID
 */
export async function getFileMetadata(fileId: string): Promise<GraphDriveItem> {
  try {
    // Try to get the file from the user's drive first
    // For app-only auth, we need to specify the drive
    const driveId = process.env.ONEDRIVE_DRIVE_ID;

    let endpoint: string;
    if (driveId) {
      endpoint = `/drives/${driveId}/items/${fileId}`;
    } else {
      // Fall back to trying the item directly (works for shared items)
      endpoint = `/drive/items/${fileId}`;
    }

    return await graphRequest<GraphDriveItem>(endpoint);
  } catch (error) {
    if (error instanceof OneDriveError) {
      throw error;
    }
    throw new OneDriveError(
      `Failed to get file metadata: ${error instanceof Error ? error.message : 'Unknown error'}`
    );
  }
}

/**
 * Fetch file content from OneDrive by file ID
 * Returns the file as an ArrayBuffer
 */
export async function fetchFileById(
  fileId: string
): Promise<{ data: ArrayBuffer; metadata: GraphDriveItem }> {
  try {
    // First, get the file metadata to get the download URL
    const metadata = await getFileMetadata(fileId);

    // Check if we have a download URL
    const downloadUrl = metadata['@microsoft.graph.downloadUrl'];
    if (!downloadUrl) {
      throw new OneDriveError(
        'File does not have a download URL. It may be a folder or unavailable.'
      );
    }

    // Download the file content
    // The download URL is pre-authenticated, so we don't need the bearer token
    const response = await fetch(downloadUrl);

    if (!response.ok) {
      throw new OneDriveError(
        `Failed to download file: ${response.status} ${response.statusText}`,
        response.status
      );
    }

    const data = await response.arrayBuffer();

    return { data, metadata };
  } catch (error) {
    if (error instanceof OneDriveError) {
      throw error;
    }
    throw new OneDriveError(
      `Failed to fetch file: ${error instanceof Error ? error.message : 'Unknown error'}`
    );
  }
}

/**
 * Fetch file content using a sharing link
 * Useful when you have a share URL instead of a file ID
 */
export async function fetchFileByShareLink(
  shareLink: string
): Promise<{ data: ArrayBuffer; metadata: GraphDriveItem }> {
  try {
    // Encode the sharing link for the Graph API
    const encodedUrl = Buffer.from(shareLink).toString('base64url');
    const shareId = `u!${encodedUrl}`;

    // Get the shared item
    const sharedItem = await graphRequest<{ driveItem: GraphDriveItem }>(
      `/shares/${shareId}/driveItem`
    );

    if (!sharedItem.driveItem) {
      throw new OneDriveError('Shared item not found');
    }

    const downloadUrl = sharedItem.driveItem['@microsoft.graph.downloadUrl'];
    if (!downloadUrl) {
      throw new OneDriveError('Shared file does not have a download URL');
    }

    // Download the file
    const response = await fetch(downloadUrl);

    if (!response.ok) {
      throw new OneDriveError(
        `Failed to download shared file: ${response.status} ${response.statusText}`,
        response.status
      );
    }

    const data = await response.arrayBuffer();

    return { data, metadata: sharedItem.driveItem };
  } catch (error) {
    if (error instanceof OneDriveError) {
      throw error;
    }
    throw new OneDriveError(
      `Failed to fetch shared file: ${error instanceof Error ? error.message : 'Unknown error'}`
    );
  }
}
