import { describe, expect, it } from "bun:test";
import { browserCommand, openUrl } from "../src/browser.js";
import { OutlookAuth } from "../src/auth.js";
import { OutlookConfigError } from "../src/errors.js";

const HOSTILE = "https://login.microsoftonline.com/$(touch /tmp/x)`id`/oauth2?a=1&b=2";

describe("browserCommand", () => {
  it("passes the URL as one argument on every platform", () => {
    expect(browserCommand(HOSTILE, "darwin")).toEqual({ command: "open", args: [HOSTILE] });
    expect(browserCommand(HOSTILE, "linux")).toEqual({ command: "xdg-open", args: [HOSTILE] });
    expect(browserCommand(HOSTILE, "win32")).toEqual({
      command: "rundll32",
      args: ["url.dll,FileProtocolHandler", HOSTILE],
    });
  });
});

describe("openUrl", () => {
  it("spawns without a shell", () => {
    const calls: Array<{ command: string; args: string[]; shell: unknown }> = [];
    openUrl(HOSTILE, (command, args, options) => {
      calls.push({ command, args, shell: options.shell });
      return { on: () => undefined, unref: () => undefined };
    });
    expect(calls).toHaveLength(1);
    expect(calls[0]!.shell).toBe(false);
    expect(calls[0]!.args).toContain(HOSTILE);
  });

  it("refuses non-http URLs", () => {
    expect(() =>
      openUrl("file:///etc/passwd", () => ({ on: () => undefined, unref: () => undefined }))
    ).toThrow();
  });
});

describe("OutlookAuth.login with a hostile tenant ID", () => {
  it("rejects before opening a browser", async () => {
    let opened = false;
    const store = { save: async () => {}, load: async () => null, clear: async () => {} };
    const auth = new OutlookAuth({ clientId: "abc", tenantId: "`touch /tmp/x`" }, store);
    await expect(
      auth.login(() => {
        opened = true;
      })
    ).rejects.toBeInstanceOf(OutlookConfigError);
    expect(opened).toBe(false);
  });
});
