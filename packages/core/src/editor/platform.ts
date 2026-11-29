// The platform the editor runs on, for the keys and pointer modifiers that differ on macOS.

/** Whether the browser reports macOS, iOS, or iPadOS. */
export function isApplePlatform(): boolean {
  if (typeof navigator === 'undefined') return false;
  const nav = navigator as Navigator & { userAgentData?: { platform?: string } };
  // An empty `userAgentData.platform` (some browsers report one) falls back to `platform`.
  return /Mac|iPhone|iPad|iPod/i.test(nav.userAgentData?.platform || nav.platform || '');
}
