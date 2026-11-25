export interface PdfLaunchContext {
  enabled: boolean;
  eligible: () => boolean;
  email?: string;
  userId?: string;
}

export function launchGuid(value?: string): string | undefined {
  const normalized = value?.replace(/^\{|\}$/g, '');
  return normalized && normalized !== '00000000-0000-0000-0000-000000000000' && /^[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}$/i.test(normalized) ? normalized : undefined;
}

// OneDrive protocol pilot: never use a numeric list item ID as fileId.
export function pdfLaunchUrl(input: { fileId?: string; siteId?: string; listId?: string; email?: string; userId?: string; webUrl: string; fileName: string }): string {
  const fileId = launchGuid(input.fileId), siteId = launchGuid(input.siteId), listId = launchGuid(input.listId), userId = launchGuid(input.userId);
  const web = new URL(input.webUrl);
  if (!fileId || !siteId || !listId || !userId || !input.email || !/^[^\s@]+@[^\s@]+$/.test(input.email) ||
    web.protocol !== 'https:' || web.username || web.password || web.search || web.hash || !/\.pdf$/i.test(input.fileName)) {
    throw new Error('The identifiers required for PDF app launching are unavailable. Use Open in new tab.');
  }
  const parameters = new URLSearchParams({ fileId, siteId: `{${siteId}}`, listId: `{${listId}}`,
    userEmail: input.email, userId, webUrl: web.href.replace(/\/$/, ''), fileName: input.fileName });
  return `odopen://openFile/?${parameters.toString().replace(/\+/g, '%20')}`;
}

// Device family is separate from the viewport-based custom-editing policy.
export function isMobilePdfPlatform(device: { userAgent: string; platform: string; maxTouchPoints: number }): boolean {
  return /Android|iPhone|iPad|iPod/i.test(device.userAgent) ||
    /iPhone|iPad|iPod/i.test(device.platform) ||
    (device.platform === 'MacIntel' && device.maxTouchPoints > 1);
}
