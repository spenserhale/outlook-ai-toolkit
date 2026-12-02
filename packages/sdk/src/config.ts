import { readFileSync, statSync } from "node:fs";
import { join } from "node:path";
import { OutlookConfigSchema, type OutlookConfig } from "./types.js";
import { OutlookConfigError } from "./errors.js";

export const GRAPH_BASE_URL = "https://graph.microsoft.com/v1.0";
export const AUTH_BASE_URL = "https://login.microsoftonline.com";

export const SCOPES = [
  "Mail.Read",
  "Mail.ReadWrite",
  "Mail.Send",
  "MailboxSettings.ReadWrite",
  "offline_access",
  "openid",
  "profile",
  "User.Read",
];

/** Keys this toolkit reads from a `.env` file. Nothing else in the file is used. */
export const DOTENV_KEYS = ["OUTLOOK_CLIENT_ID", "OUTLOOK_TENANT_ID", "OUTLOOK_PROFILE"] as const;
export type DotenvKey = (typeof DOTENV_KEYS)[number];

/** Dotenv files read, in order, from the working folder only. */
const DOTENV_FILES = [".env.local", ".env"];

const TENANT_ALIASES = new Set(["common", "consumers", "organizations"]);
const GUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const DOMAIN_RE = /^(?=.{1,253}$)[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?(?:\.[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?)+$/i;

export const TENANT_ID_HELP =
  'Use "consumers" (personal accounts), "common", "organizations", a tenant GUID, or a tenant domain such as contoso.onmicrosoft.com.';

/**
 * A tenant ID becomes part of the sign-in URL, so only the forms Microsoft
 * accepts are allowed: an alias, a GUID, or a domain name.
 */
export function isValidTenantId(tenantId: string): boolean {
  return TENANT_ALIASES.has(tenantId.toLowerCase()) || GUID_RE.test(tenantId) || DOMAIN_RE.test(tenantId);
}

export function resolveAuthority(tenantId: string): string {
  if (!isValidTenantId(tenantId)) {
    throw new OutlookConfigError(`Invalid tenant ID. ${TENANT_ID_HELP}`, "CONFIG_INVALID");
  }
  const t = tenantId.toLowerCase();
  if (t === "common" || t === "consumers") {
    return `${AUTH_BASE_URL}/consumers`;
  }
  return `${AUTH_BASE_URL}/${tenantId}`;
}

function parseEnvLine(line: string): [string, string] | null {
  const trimmed = line.trim();
  if (!trimmed || trimmed.startsWith("#")) return null;
  const sep = trimmed.indexOf("=");
  if (sep <= 0) return null;
  const key = trimmed.slice(0, sep).trim().replace(/^export\s+/, "");
  let value = trimmed.slice(sep + 1).trim();
  if (
    value.length >= 2 &&
    ((value.startsWith('"') && value.endsWith('"')) ||
      (value.startsWith("'") && value.endsWith("'")))
  ) {
    value = value.slice(1, -1);
  }
  return [key, value];
}

function readDotenvFile(filePath: string, key: string): string | undefined {
  let isFile: boolean;
  try {
    isFile = statSync(filePath).isFile();
  } catch {
    return undefined; // missing
  }
  if (!isFile) return undefined; // e.g. a directory named .env is not a dotenv file
  let text: string;
  try {
    text = readFileSync(filePath, "utf8");
  } catch (err) {
    const code = (err as NodeJS.ErrnoException).code ?? "read error";
    throw new OutlookConfigError(
      `Could not read ${filePath} (${code}). Fix its permissions, remove it, or export the settings instead.`,
      "CONFIG_INVALID"
    );
  }
  let found: string | undefined;
  for (const line of text.split(/\r?\n/)) {
    const parsed = parseEnvLine(line);
    if (parsed && parsed[0] === key) found = parsed[1];
  }
  return found;
}

/** Where a setting came from, for error messages. Never holds the value. */
export interface SettingSource {
  kind: "argument" | "environment" | "dotenv";
  /** Absolute path of the dotenv file, when kind is "dotenv". */
  file?: string;
}

export interface Setting {
  value: string;
  source: SettingSource;
}

/**
 * Read one of this toolkit's keys from `.env.local` or `.env` in the working
 * folder. Parent folders are never searched, and the file is never copied
 * into `process.env`.
 */
export function readLocalDotenv(key: DotenvKey, cwd: string = process.cwd()): Setting | undefined {
  for (const name of DOTENV_FILES) {
    const file = join(cwd, name);
    const value = readDotenvFile(file, key);
    if (value !== undefined && value !== "") return { value, source: { kind: "dotenv", file } };
  }
  return undefined;
}

/**
 * Resolve a setting from the exported environment, then the working folder's
 * dotenv files. `bun run` copies the working folder's dotenv files into
 * `process.env` before our code runs, so an environment value equal to the
 * file's value is attributed to the file (best effort for source runs; the
 * standalone binary is built with dotenv autoloading off).
 */
export function readSetting(key: DotenvKey, cwd: string = process.cwd()): Setting | undefined {
  const exported = process.env[key];
  if (exported !== undefined && exported !== "") {
    // The file is only consulted here to attribute the value; an unreadable
    // file must not stop an exported value from resolving.
    let fromFile: Setting | undefined;
    try {
      fromFile = readLocalDotenv(key, cwd);
    } catch {
      fromFile = undefined;
    }
    if (fromFile && fromFile.value === exported) return fromFile;
    return { value: exported, source: { kind: "environment" } };
  }
  return readLocalDotenv(key, cwd);
}

export function describeSource(key: string, source: SettingSource): string {
  switch (source.kind) {
    case "dotenv":
      return `${key} from ${source.file}`;
    case "environment":
      return `${key} from the environment`;
    default:
      return key;
  }
}

export function resolveConfig(
  overrides: Partial<OutlookConfig> = {},
  cwd: string = process.cwd()
): OutlookConfig {
  const clientId: Setting | undefined =
    overrides.clientId !== undefined
      ? { value: overrides.clientId, source: { kind: "argument" } }
      : readSetting("OUTLOOK_CLIENT_ID", cwd);
  const tenantId: Setting | undefined =
    overrides.tenantId !== undefined
      ? { value: overrides.tenantId, source: { kind: "argument" } }
      : readSetting("OUTLOOK_TENANT_ID", cwd);

  // Check the tenant first: a present-but-invalid tenant must stop here even
  // when the client ID is missing, so callers never fall back to another account.
  if (tenantId && tenantId.value !== "" && !isValidTenantId(tenantId.value)) {
    const what =
      tenantId.source.kind === "argument"
        ? "The tenant ID"
        : describeSource("OUTLOOK_TENANT_ID", tenantId.source);
    throw new OutlookConfigError(
      `${what} is not a valid tenant ID, so nothing was sent. ${TENANT_ID_HELP}`,
      "CONFIG_INVALID"
    );
  }

  const result = OutlookConfigSchema.safeParse({
    clientId: clientId?.value ?? "",
    tenantId: tenantId?.value ?? "",
  });
  if (!result.success) {
    const missing = result.error.errors.map((e) => e.message).join("; ");
    throw new OutlookConfigError(
      `${missing}. Set OUTLOOK_CLIENT_ID and OUTLOOK_TENANT_ID.`
    );
  }
  return result.data;
}
