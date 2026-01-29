/**
 * Utilities for handling SharePoint and OneDrive share links
 */

/**
 * Check if a string is a SharePoint/OneDrive share URL
 */
export function isSharePointUrl(input: string): boolean {
  try {
    const url = new URL(input);
    return (
      url.hostname.includes('sharepoint.com') ||
      url.hostname.includes('onedrive.live.com') ||
      url.hostname.includes('-my.sharepoint.com')
    );
  } catch {
    return false;
  }
}

/**
 * Convert a SharePoint/OneDrive share URL to an embed URL
 *
 * SharePoint share URLs come in several formats:
 * - https://tenant-my.sharepoint.com/:p:/r/personal/.../file.pptx?d=docid&...
 * - https://tenant.sharepoint.com/:p:/s/site/.../file.pptx?...
 * - https://onedrive.live.com/view.aspx?...
 *
 * This function attempts to convert them to embeddable format
 */
export function convertToEmbedUrl(shareUrl: string): string | null {
  try {
    const url = new URL(shareUrl);

    // OneDrive personal (live.com)
    if (url.hostname.includes('onedrive.live.com')) {
      // Try to use the embed endpoint
      const params = new URLSearchParams(url.search);
      const resid = params.get('resid') || params.get('id');
      if (resid) {
        return `https://onedrive.live.com/embed?resid=${resid}`;
      }
      // Fall back to Office viewer
      return `https://view.officeapps.live.com/op/embed.aspx?src=${encodeURIComponent(shareUrl)}`;
    }

    // SharePoint (including OneDrive for Business)
    if (url.hostname.includes('sharepoint.com')) {
      const params = new URLSearchParams(url.search);
      const docId = params.get('d');
      const shareToken = params.get('e');

      // Method 1: Try the powerpoint embed endpoint directly
      // Format: https://tenant-my.sharepoint.com/:p:/r/personal/...?d=docid&e=token&action=embedview
      if (shareUrl.includes('/:p:') || shareUrl.includes('/:x:') || shareUrl.includes('/:w:')) {
        // Just add action=embedview to the existing share URL
        const embedUrl = new URL(shareUrl);
        embedUrl.searchParams.set('action', 'embedview');
        // Remove web=1 as it can interfere with embed
        embedUrl.searchParams.delete('web');
        return embedUrl.toString();
      }

      // Method 2: Try Doc.aspx format for other SharePoint URLs
      if (docId) {
        const personalMatch = url.pathname.match(/\/personal\/([^/]+)/);
        const siteMatch = url.pathname.match(/(\/sites?\/[^/]+)/);

        const basePath = personalMatch
          ? `/personal/${personalMatch[1]}`
          : siteMatch
          ? siteMatch[1]
          : null;

        if (basePath) {
          const tenant = url.hostname;
          const cleanDocId = docId.startsWith('w') ? docId.substring(1) : docId;
          let embedUrl = `https://${tenant}${basePath}/_layouts/15/Doc.aspx?sourcedoc=%7B${cleanDocId}%7D&action=embedview`;
          // Include the share token if present for auth
          if (shareToken) {
            embedUrl += `&e=${shareToken}`;
          }
          return embedUrl;
        }
      }

      // Method 3: Last resort - use the share URL with action=embedview
      const fallbackUrl = new URL(shareUrl);
      fallbackUrl.searchParams.set('action', 'embedview');
      return fallbackUrl.toString();
    }

    return null;
  } catch (error) {
    console.error('Failed to convert share URL:', error);
    return null;
  }
}

/**
 * Extract the tenant identifier from a SharePoint URL
 * e.g., "cookmedical-my.sharepoint.com" → "cookmedical.onmicrosoft.com"
 */
export function extractTenantFromUrl(shareUrl: string): string | null {
  try {
    const url = new URL(shareUrl);
    const hostname = url.hostname;

    // Pattern: {tenant}-my.sharepoint.com (OneDrive for Business)
    // Pattern: {tenant}.sharepoint.com (SharePoint site)
    const match = hostname.match(/^([^.]+?)(?:-my)?\.sharepoint\.com$/);
    if (match) {
      // Return the tenant name - MSAL will resolve it
      return match[1];
    }

    return null;
  } catch {
    return null;
  }
}

/**
 * Extract filename from a SharePoint URL
 */
export function extractFilename(shareUrl: string): string | null {
  try {
    const url = new URL(shareUrl);
    // Look for .pptx, .xlsx, .docx in the pathname
    const fileMatch = url.pathname.match(/([^/]+\.(pptx|xlsx|docx|pdf))(?:\?|$)/i);
    if (fileMatch) {
      return decodeURIComponent(fileMatch[1]);
    }
    return null;
  } catch {
    return null;
  }
}
