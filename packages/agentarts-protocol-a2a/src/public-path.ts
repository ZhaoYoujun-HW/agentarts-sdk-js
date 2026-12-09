/** Public HTTP path before the gateway removes the optional deployment prefix. */
export function advertisedPath(mountPath: string, publicPathPrefix = ''): string {
  return publicPathPrefix.replace(/\/$/, '') + mountPath;
}
