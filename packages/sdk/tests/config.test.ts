import { describe, expect, it, beforeEach, afterEach } from "bun:test";
import { resolveConfig, resolveAuthority, SCOPES } from "../src/config.js";
import { OutlookConfigError } from "../src/errors.js";

describe("resolveAuthority", () => {
  it("maps 'consumers' to consumers authority", () => {
    expect(resolveAuthority("consumers")).toBe(
      "https://login.microsoftonline.com/consumers"
    );
  });

  it("maps 'common' to consumers authority (MSA-capable)", () => {
    expect(resolveAuthority("common")).toBe(
      "https://login.microsoftonline.com/consumers"
    );
  });

  it("maps a GUID tenant to tenant-specific authority", () => {
    const guid = "11111111-2222-3333-4444-555555555555";
    expect(resolveAuthority(guid)).toBe(
      `https://login.microsoftonline.com/${guid}`
    );
  });
});

describe("SCOPES", () => {
  it("includes MailboxSettings.ReadWrite for messageRules", () => {
    expect(SCOPES).toContain("MailboxSettings.ReadWrite");
  });
});

describe("resolveConfig", () => {
  const origClientId = process.env.OUTLOOK_CLIENT_ID;
  const origTenantId = process.env.OUTLOOK_TENANT_ID;

  beforeEach(() => {
    delete process.env.OUTLOOK_CLIENT_ID;
    delete process.env.OUTLOOK_TENANT_ID;
  });

  afterEach(() => {
    if (origClientId !== undefined) process.env.OUTLOOK_CLIENT_ID = origClientId;
    else delete process.env.OUTLOOK_CLIENT_ID;
    if (origTenantId !== undefined) process.env.OUTLOOK_TENANT_ID = origTenantId;
    else delete process.env.OUTLOOK_TENANT_ID;
  });

  it("throws OutlookConfigError when clientId is missing", () => {
    process.env.OUTLOOK_TENANT_ID = "consumers";
    expect(() => resolveConfig()).toThrow(OutlookConfigError);
  });

  it("throws OutlookConfigError when tenantId is missing", () => {
    process.env.OUTLOOK_CLIENT_ID = "abc123";
    expect(() => resolveConfig()).toThrow(OutlookConfigError);
  });

  it("reads from env vars", () => {
    process.env.OUTLOOK_CLIENT_ID = "env-client";
    process.env.OUTLOOK_TENANT_ID = "consumers";
    const config = resolveConfig();
    expect(config.clientId).toBe("env-client");
    expect(config.tenantId).toBe("consumers");
  });

  it("overrides take precedence over env vars", () => {
    process.env.OUTLOOK_CLIENT_ID = "env-client";
    process.env.OUTLOOK_TENANT_ID = "consumers";
    const config = resolveConfig({ clientId: "override-client" });
    expect(config.clientId).toBe("override-client");
    expect(config.tenantId).toBe("consumers");
  });
});

describe("tenant ID validation", () => {
  it("accepts aliases, GUIDs and tenant domains", async () => {
    const { isValidTenantId } = await import("../src/config.js");
    for (const t of [
      "consumers",
      "common",
      "organizations",
      "Common",
      "11111111-2222-3333-4444-555555555555",
      "contoso.onmicrosoft.com",
      "example.co.uk",
    ]) {
      expect(isValidTenantId(t)).toBe(true);
    }
  });

  it("rejects shell characters, paths and URLs", async () => {
    const { isValidTenantId } = await import("../src/config.js");
    for (const t of [
      "`touch /tmp/x`",
      "$(touch /tmp/x)",
      'consumers"; touch /tmp/x; "',
      "a b",
      "../evil",
      "evil.com/path",
      "user@evil.com",
      "https://evil.com",
      "guid-123",
      "",
    ]) {
      expect(isValidTenantId(t)).toBe(false);
    }
  });

  it("resolveAuthority refuses an invalid tenant", () => {
    expect(() => resolveAuthority("$(touch /tmp/x)")).toThrow(OutlookConfigError);
  });
});

describe("dotenv lookup", () => {
  const KEYS = ["OUTLOOK_CLIENT_ID", "OUTLOOK_TENANT_ID", "OUTLOOK_PROFILE", "HTTPS_PROXY_TEST_ONLY"];
  const saved: Record<string, string | undefined> = {};
  let root: string;
  let child: string;

  beforeEach(async () => {
    const { mkdtempSync, mkdirSync } = await import("node:fs");
    const { tmpdir } = await import("node:os");
    const { join } = await import("node:path");
    for (const k of KEYS) {
      saved[k] = process.env[k];
      delete process.env[k];
    }
    root = mkdtempSync(join(tmpdir(), "outlook-dotenv-"));
    child = join(root, "child");
    mkdirSync(child);
  });

  afterEach(async () => {
    const { rmSync } = await import("node:fs");
    for (const k of KEYS) {
      if (saved[k] === undefined) delete process.env[k];
      else process.env[k] = saved[k];
    }
    rmSync(root, { recursive: true, force: true });
  });

  async function write(dir: string, name: string, body: string) {
    const { writeFileSync } = await import("node:fs");
    const { join } = await import("node:path");
    writeFileSync(join(dir, name), body);
  }

  it("ignores a .env in a parent folder", async () => {
    await write(root, ".env", "OUTLOOK_CLIENT_ID=parent-client\nOUTLOOK_TENANT_ID=consumers\n");
    expect(() => resolveConfig({}, child)).toThrow(OutlookConfigError);
  });

  it("reads .env from the working folder", async () => {
    await write(child, ".env", "OUTLOOK_CLIENT_ID=local-client\nOUTLOOK_TENANT_ID=consumers\n");
    expect(resolveConfig({}, child)).toEqual({ clientId: "local-client", tenantId: "consumers" });
  });

  it("prefers .env.local over .env in the same folder", async () => {
    await write(child, ".env", "OUTLOOK_CLIENT_ID=from-env\nOUTLOOK_TENANT_ID=consumers\n");
    await write(child, ".env.local", "OUTLOOK_CLIENT_ID=from-local\n");
    expect(resolveConfig({}, child).clientId).toBe("from-local");
  });

  it("keeps exported variables ahead of .env", async () => {
    await write(child, ".env", "OUTLOOK_CLIENT_ID=from-file\nOUTLOOK_TENANT_ID=consumers\n");
    process.env.OUTLOOK_CLIENT_ID = "from-env";
    expect(resolveConfig({}, child).clientId).toBe("from-env");
  });

  it("never copies the file into process.env, and ignores other keys", async () => {
    await write(
      child,
      ".env",
      "OUTLOOK_CLIENT_ID=local-client\nOUTLOOK_TENANT_ID=consumers\nHTTPS_PROXY_TEST_ONLY=http://127.0.0.1:1\n"
    );
    resolveConfig({}, child);
    expect(process.env.OUTLOOK_CLIENT_ID).toBeUndefined();
    expect(process.env.HTTPS_PROXY_TEST_ONLY).toBeUndefined();
  });

  it("rejects a .env tenant with shell characters and names the file, not the value", async () => {
    const { join } = await import("node:path");
    await write(child, ".env", "OUTLOOK_CLIENT_ID=abc\nOUTLOOK_TENANT_ID='`touch /tmp/pwned`'\n");
    let err: unknown;
    try {
      resolveConfig({}, child);
    } catch (e) {
      err = e;
    }
    expect(err).toBeInstanceOf(OutlookConfigError);
    const e = err as OutlookConfigError;
    expect(e.code).toBe("CONFIG_INVALID");
    expect(e.message).toContain("OUTLOOK_TENANT_ID");
    expect(e.message).toContain(join(child, ".env"));
    expect(e.message).not.toContain("touch");
  });

  it("rejects an invalid .env tenant even when the client ID is missing", async () => {
    await write(child, ".env", "OUTLOOK_TENANT_ID=$(touch /tmp/pwned)\n");
    let err: unknown;
    try {
      resolveConfig({}, child);
    } catch (e) {
      err = e;
    }
    expect(err).toBeInstanceOf(OutlookConfigError);
    expect((err as OutlookConfigError).code).toBe("CONFIG_INVALID");
  });

  it("still reports a missing client ID as CONFIG_ERROR when the tenant is valid", async () => {
    await write(child, ".env", "OUTLOOK_TENANT_ID=consumers\n");
    let err: unknown;
    try {
      resolveConfig({}, child);
    } catch (e) {
      err = e;
    }
    expect((err as OutlookConfigError).code).toBe("CONFIG_ERROR");
  });

  it("resolves exported values when the working-folder .env cannot be read", async () => {
    const { chmodSync } = await import("node:fs");
    const { join } = await import("node:path");
    await write(child, ".env", "OUTLOOK_CLIENT_ID=from-file\n");
    chmodSync(join(child, ".env"), 0o000);
    process.env.OUTLOOK_CLIENT_ID = "from-env";
    process.env.OUTLOOK_TENANT_ID = "consumers";
    try {
      expect(resolveConfig({}, child)).toEqual({ clientId: "from-env", tenantId: "consumers" });
    } finally {
      chmodSync(join(child, ".env"), 0o600);
    }
  });

  it("reports an unreadable .env as CONFIG_INVALID naming the file when nothing is exported", async () => {
    const { chmodSync } = await import("node:fs");
    const { join } = await import("node:path");
    const file = join(child, ".env");
    await write(child, ".env", "OUTLOOK_CLIENT_ID=from-file\n");
    chmodSync(file, 0o000);
    let err: unknown;
    try {
      resolveConfig({}, child);
    } catch (e) {
      err = e;
    } finally {
      chmodSync(file, 0o600);
    }
    expect((err as OutlookConfigError).code).toBe("CONFIG_INVALID");
    expect((err as OutlookConfigError).message).toContain(file);
  });

  it("ignores a directory named .env", async () => {
    const { mkdirSync } = await import("node:fs");
    const { join } = await import("node:path");
    mkdirSync(join(child, ".env"));
    process.env.OUTLOOK_CLIENT_ID = "from-env";
    process.env.OUTLOOK_TENANT_ID = "consumers";
    expect(resolveConfig({}, child).clientId).toBe("from-env");
    delete process.env.OUTLOOK_CLIENT_ID;
    expect(() => resolveConfig({}, child)).toThrow(OutlookConfigError);
  });

  it("attributes an exported value equal to the file's value to the file (bun run copies .env)", async () => {
    const { readSetting } = await import("../src/config.js");
    const { join } = await import("node:path");
    await write(child, ".env", "OUTLOOK_TENANT_ID=consumers\n");
    process.env.OUTLOOK_TENANT_ID = "consumers";
    expect(readSetting("OUTLOOK_TENANT_ID", child)?.source).toEqual({ kind: "dotenv", file: join(child, ".env") });
    process.env.OUTLOOK_TENANT_ID = "organizations";
    expect(readSetting("OUTLOOK_TENANT_ID", child)?.source).toEqual({ kind: "environment" });
  });
});
