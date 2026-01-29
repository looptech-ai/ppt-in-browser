/**
 * Fetch files from SharePoint/OneDrive using Microsoft Graph API
 */

import { IPublicClientApplication } from '@azure/msal-browser';

const GRAPH_SCOPES = ['Files.Read', 'Files.Read.All'];

/**
 * Extract the drive item path from a SharePoint share URL
 */
function extractGraphPath(shareUrl: string): { driveId: string; itemPath: string } | null {
  try {
    const url = new URL(shareUrl);

    // Extract the document ID from share URL
    // Format: https://tenant-my.sharepoint.com/:p:/r/personal/user_domain/Documents/path/file.pptx?d=docid
    const params = new URLSearchParams(url.search);
    const docId = params.get('d');

    if (!docId) {
      return null;
    }

    // The share link contains encoded path info
    // We need to use the sharing API or the item ID approach
    // For now, we'll use the shares endpoint which can resolve share links

    return {
      driveId: 'shares',
      itemPath: shareUrl, // Pass the full URL for the shares API
    };
  } catch {
    return null;
  }
}

/**
 * Fetch a file from SharePoint using the user's access token
 */
export async function fetchSharePointFile(
  shareUrl: string,
  msalInstance: IPublicClientApplication
): Promise<{ data: ArrayBuffer; filename: string; mimeType: string }> {
  // Get access token
  const accounts = msalInstance.getAllAccounts();
  if (accounts.length === 0) {
    throw new Error('No authenticated user. Please sign in first.');
  }

  let tokenResponse;
  try {
    // Try silent token acquisition first
    tokenResponse = await msalInstance.acquireTokenSilent({
      scopes: GRAPH_SCOPES,
      account: accounts[0],
    });
  } catch {
    // Fall back to popup if silent fails
    tokenResponse = await msalInstance.acquireTokenPopup({
      scopes: GRAPH_SCOPES,
    });
  }

  const accessToken = tokenResponse.accessToken;

  // Use the shares API to resolve the share link
  // Encode the share URL to base64url format
  const encodedUrl = btoa(shareUrl)
    .replace(/\+/g, '-')
    .replace(/\//g, '_')
    .replace(/=+$/, '');

  const shareToken = `u!${encodedUrl}`;

  // First, get the driveItem info
  const itemResponse = await fetch(
    `https://graph.microsoft.com/v1.0/shares/${shareToken}/driveItem`,
    {
      headers: {
        Authorization: `Bearer ${accessToken}`,
      },
    }
  );

  if (!itemResponse.ok) {
    const errorText = await itemResponse.text();
    console.error('Graph API error:', errorText);
    throw new Error(`Failed to access file: ${itemResponse.status} ${itemResponse.statusText}`);
  }

  const itemData = await itemResponse.json();
  const filename = itemData.name || 'presentation.pptx';
  const mimeType =
    itemData.file?.mimeType ||
    'application/vnd.openxmlformats-officedocument.presentationml.presentation';

  // Now fetch the actual file content
  const contentResponse = await fetch(
    `https://graph.microsoft.com/v1.0/shares/${shareToken}/driveItem/content`,
    {
      headers: {
        Authorization: `Bearer ${accessToken}`,
      },
    }
  );

  if (!contentResponse.ok) {
    throw new Error(`Failed to download file: ${contentResponse.status} ${contentResponse.statusText}`);
  }

  const data = await contentResponse.arrayBuffer();

  return { data, filename, mimeType };
}

/**
 * Check if we can auto-fetch (user is authenticated)
 */
export function canAutoFetch(msalInstance: IPublicClientApplication | null): boolean {
  if (!msalInstance) return false;
  return msalInstance.getAllAccounts().length > 0;
}
