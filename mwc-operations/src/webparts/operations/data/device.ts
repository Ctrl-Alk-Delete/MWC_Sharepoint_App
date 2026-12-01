export interface DeviceSignals {
  userAgent: string;
  platform: string;
  maxTouchPoints: number;
  userAgentData?: { mobile?: boolean };
}

export function isPhoneOrTablet(device: DeviceSignals): boolean {
  return device.userAgentData?.mobile === true || /Android|iPhone|iPad|iPod/i.test(device.userAgent) ||
    /iPhone|iPad|iPod/i.test(device.platform) ||
    (/MacIntel/i.test(device.platform) && device.maxTouchPoints > 1);
}

// Best-effort presentation policy, never an authorization boundary. Mobile
// signals take precedence over desktop tokens (Android also reports Linux).
export function isDesktopDevice(device: DeviceSignals = navigator): boolean {
  if (isPhoneOrTablet(device)) return false;
  return /Windows NT|Macintosh|Mac OS X|X11.*Linux|CrOS/i.test(device.userAgent) ||
    /^(Win|Mac|Linux|CrOS)/i.test(device.platform);
}

export function canEditOnDevice(enabled: boolean, device: DeviceSignals = navigator): boolean {
  return enabled && isDesktopDevice(device);
}

export function editingRestriction(enabled: boolean, device: DeviceSignals = navigator): string {
  if (!enabled) return 'Desktop editing is disabled for this web part.';
  if (isPhoneOrTablet(device)) return 'Custom editing is unavailable on phones and tablets.';
  if (!isDesktopDevice(device)) return 'Custom editing is unavailable because this device is not recognized as a supported desktop.';
  return '';
}
