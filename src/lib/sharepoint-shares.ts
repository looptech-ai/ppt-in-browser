/**
 * SharePoint/OneDrive file access via Shares API
 *
 * This module provides methods to access shared files from SharePoint and OneDrive
 * using the Microsoft Graph Shares API, which can work with shared links without
 * requiring full OAuth authentication for publicly shared files.
 *
 * @see https://learn.microsoft.com/en-us/graph/api/shares-get
 */

/**
 * Encodes a sharing URL into a sharing token for the Graph API
 *
 * The encoding process:
 * 1. Base64 encode the URL
 * 2. Replace + with -, / with _, and remove trailing =
 * 3. Prefix with "u!"
 */
export function encodeSharingUrl(sharingUrl: string): string {
  // Base64 encode
  const base64 = btoa(sharingUrl);

  // URL-safe base64: replace + with -, / with _, remove trailing =
  const urlSafe = base64
    .replace(/\+/g, '-')
    .replace(/\//g, '_')
    .replace(/=+$/, '');

  // Prefix with "u!"
  return `u!${urlSafe}`;
}

/**
 * Response from the Graph API shares endpoint
 */
interface SharesResponse {
  id: string;
  name: string;
  webUrl: string;
  file?: {
    mimeType: string;
  };
  "@microsoft.graph.downloadUrl"?: string;
  error?: {
    code: string;
    message: string;
  };
}

/**
 * Fetches file information from a sharing URL using the Graph API
 *
 * Note: This only works for files shared with "Anyone with the link" or
 * if you provide a valid access token for authenticated access.
 */
export async function getSharedFileInfo(
  sharingUrl: string,
  accessToken?: string
): Promise<SharesResponse> {
  const sharingToken = encodeSharingUrl(sharingUrl);
  const graphUrl = `https://graph.microsoft.com/v1.0/shares/${sharingToken}/driveItem`;

  const headers: HeadersInit = {
    'Accept': 'application/json',
  };

  if (accessToken) {
    headers['Authorization'] = `Bearer ${accessToken}`;
  }

  const response = await fetch(graphUrl, { headers });

  if (!response.ok) {
    const error = await response.json().catch(() => ({}));
    throw new Error(
      error.error?.message ||
      `Failed to fetch shared file: ${response.status} ${response.statusText}`
    );
  }

  return response.json();
}

/**
 * Attempts to get a direct download URL for a shared file
 *
 * For publicly shared files, this may return a download URL directly.
 * For authenticated access, you'll need to pass an access token.
 */
export async function getSharedFileDownloadUrl(
  sharingUrl: string,
  accessToken?: string
): Promise<string> {
  const fileInfo = await getSharedFileInfo(sharingUrl, accessToken);

  // The download URL is typically in this field
  const downloadUrl = fileInfo["@microsoft.graph.downloadUrl"];

  if (!downloadUrl) {
    throw new Error("No download URL available for this file. It may require authentication.");
  }

  return downloadUrl;
}

/**
 * Downloads a shared file as an ArrayBuffer
 */
export async function downloadSharedFile(
  sharingUrl: string,
  accessToken?: string
): Promise<ArrayBuffer> {
  const downloadUrl = await getSharedFileDownloadUrl(sharingUrl, accessToken);

  const response = await fetch(downloadUrl);

  if (!response.ok) {
    throw new Error(`Failed to download file: ${response.status} ${response.statusText}`);
  }

  return response.arrayBuffer();
}

/**
 * Direct link hack for SharePoint files
 *
 * Attempts to construct a direct download URL by manipulating the SharePoint URL.
 * This works for some publicly accessible files.
 */
export function tryDirectDownloadUrl(sharePointUrl: string): string | null {
  try {
    const url = new URL(sharePointUrl);

    // Check if it's a SharePoint URL
    if (!url.hostname.includes('sharepoint.com')) {
      return null;
    }

    // Try adding download=1 parameter
    url.searchParams.set('download', '1');

    return url.toString();
  } catch {
    return null;
  }
}

/**
 * Attempts to download a file using the direct link hack
 *
 * This method tries various URL manipulations to get a direct download.
 * It's less reliable than the Graph API but works for some public files.
 */
export async function tryDirectDownload(sharePointUrl: string): Promise<ArrayBuffer | null> {
  const directUrl = tryDirectDownloadUrl(sharePointUrl);

  if (!directUrl) {
    return null;
  }

  try {
    const response = await fetch(directUrl, {
      redirect: 'follow',
    });

    if (!response.ok) {
      return null;
    }

    // Check if we got the actual file or a login page
    const contentType = response.headers.get('content-type');
    if (contentType?.includes('text/html')) {
      // Probably redirected to a login page
      return null;
    }

    return response.arrayBuffer();
  } catch {
    return null;
  }
}

/**
 * Detects if a URL is a SharePoint or OneDrive sharing URL
 */
export function isSharePointOrOneDriveUrl(url: string): boolean {
  try {
    const parsed = new URL(url);
    return (
      parsed.hostname.includes('sharepoint.com') ||
      parsed.hostname.includes('onedrive.live.com') ||
      parsed.hostname.includes('1drv.ms')
    );
  } catch {
    return false;
  }
}

/**
 * Extracts the file name from a SharePoint/OneDrive URL
 */
export function extractFileName(url: string): string | null {
  try {
    const parsed = new URL(url);
    const pathname = decodeURIComponent(parsed.pathname);
    const parts = pathname.split('/');
    const fileName = parts[parts.length - 1];

    // Check if it looks like a file name
    if (fileName && fileName.includes('.')) {
      return fileName;
    }

    return null;
  } catch {
    return null;
  }
}
