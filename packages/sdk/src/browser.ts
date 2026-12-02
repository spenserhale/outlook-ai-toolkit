import { spawn } from "node:child_process";

export interface BrowserCommand {
  command: string;
  args: string[];
}

/**
 * The program and argument list that open `url` in the default browser.
 * The URL is passed as a single argument and never goes through a shell.
 */
export function browserCommand(url: string, platform: NodeJS.Platform = process.platform): BrowserCommand {
  if (platform === "darwin") return { command: "open", args: [url] };
  // `start` is a cmd.exe builtin and would need a shell; rundll32 does not.
  if (platform === "win32") return { command: "rundll32", args: ["url.dll,FileProtocolHandler", url] };
  return { command: "xdg-open", args: [url] };
}

type Spawner = (
  command: string,
  args: string[],
  options: { stdio: "ignore"; detached: boolean; shell: false }
) => { on(event: "error", listener: (err: Error) => void): unknown; unref(): void };

/** Open an http(s) URL in the default browser without a shell. Failures are ignored. */
export function openUrl(url: string, spawner: Spawner = spawn as unknown as Spawner): void {
  const parsed = new URL(url);
  if (parsed.protocol !== "https:" && parsed.protocol !== "http:") {
    throw new Error(`Refusing to open a non-http URL: ${parsed.protocol}`);
  }
  const { command, args } = browserCommand(url);
  try {
    const child = spawner(command, args, { stdio: "ignore", detached: true, shell: false });
    child.on("error", () => {});
    child.unref();
  } catch {
    // No browser launcher available; the caller prints the URL as a fallback.
  }
}
