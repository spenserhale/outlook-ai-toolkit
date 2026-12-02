import { openUrl } from "@outlook-toolkit/sdk";

export function openBrowser(url: string): void {
  openUrl(url);
  process.stderr.write(`Opening browser for Microsoft sign-in...\n`);
  process.stderr.write(`If browser does not open, visit:\n${url}\n`);
}
