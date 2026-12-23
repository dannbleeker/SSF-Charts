/**
 * Give a downloaded file's object URL back, but not in the click that started the download.
 *
 * `a.click()` only starts the download; Firefox and Safari fetch the blob after the handler has returned, and a URL
 * revoked in the same turn can cancel it. Long enough for the browser to have picked the file up, and not tied to
 * the click. The one place that says how long, for every download in the pane.
 */
export const DOWNLOAD_URL_LIFETIME_MS = 60_000;

export function revokeDownloadUrlLater(url: string): void {
  setTimeout(() => URL.revokeObjectURL(url), DOWNLOAD_URL_LIFETIME_MS);
}
