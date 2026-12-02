# Changelog

Notable changes to the outlook-ai-toolkit CLI, SDK and MCP server. Release
notes on GitHub summarise each version; this file records the details.

## 0.1.2 — 2026-12-01

### Security

- The standalone binary no longer loads `bunfig.toml` or `.env` from the folder
  it runs in. Previously, files in an untrusted folder could run code inside the
  CLI or redirect its network traffic, including sign-in and Microsoft Graph
  requests.
- `OUTLOOK_TENANT_ID` is now validated (`consumers`, `common`, `organizations`,
  a tenant GUID, or a tenant domain). Any other value stops with a config error
  (exit code 3) that names the setting and where it came from, before anything
  is sent or opened. An invalid value no longer falls back silently to the
  default profile.
- The sign-in browser is now launched without a shell, so no part of the
  sign-in URL can be interpreted as a command.

### Fixed

- Release builds install from a lockfile that matches the manifests again;
  `@types/bun` is pinned to a range instead of `latest`, which had broken
  `bun install --frozen-lockfile`.

### Changed (breaking)

- **A `.env` file in a parent folder is no longer read.** Only `.env.local` and
  `.env` in the current working folder are checked, and only the `OUTLOOK_*`
  keys in them. Run `outlook` from the folder that holds your `.env`, export the
  variables, or (recommended) run `outlook login` to save a profile.
- `OUTLOOK_PROFILE` can still be set in `.env`; it is now read from the working
  folder's file by the toolkit itself rather than through Bun's autoloading.
- The README's MCP example now starts the server with `bun --no-env-file run`,
  so a `.env` in the server's working folder isn't loaded into its environment.
