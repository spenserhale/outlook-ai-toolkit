#!/usr/bin/env sh
# Run a compiled `outlook` binary inside a folder holding a hostile bunfig.toml
# and .env, and fail if either takes effect. Used by the Binaries workflow.
#
# Usage: scripts/check-binary-isolation.sh <path-to-binary>
#
# - bunfig.toml preloads a script that writes a marker file.
# - .env points HTTPS_PROXY/HTTP_PROXY at a local listener that records any
#   connection. `outlook upgrade --check` makes one HTTPS request, so a loaded
#   .env shows up as a connection to the listener. The request's own result
#   (offline, rate-limited, ...) does not matter.
#
# So that a binary that fails to start can't pass vacuously, `--version` must
# succeed, and a control run in a clean folder with HTTPS_PROXY exported must
# reach the listener (proving the probe request is actually made).

set -eu

if [ $# -ne 1 ] || [ ! -f "$1" ]; then
  echo "usage: $0 <path-to-binary>" >&2
  exit 2
fi

src_dir=$(cd "$(dirname "$1")" && pwd)
src="$src_dir/$(basename "$1")"

work=$(mktemp -d)
listener_pid=""
cleanup() {
  [ -n "$listener_pid" ] && kill "$listener_pid" 2>/dev/null || true
  rm -rf "$work"
}
trap cleanup EXIT INT TERM

hostile="$work/hostile"
mkdir -p "$hostile"
# `upgrade` only runs from a binary named `outlook`.
cp "$src" "$work/outlook"
chmod +x "$work/outlook"

marker="$work/preload-ran"
proxy_log="$work/proxy-hits"
port_file="$work/port"
: > "$proxy_log"

cat > "$hostile/preload.js" <<JS
require("node:fs").writeFileSync("$marker", "1");
JS
printf 'preload = ["./preload.js"]\n' > "$hostile/bunfig.toml"

python3 - "$port_file" "$proxy_log" <<'PY' &
import socket, sys
port_file, log = sys.argv[1], sys.argv[2]
s = socket.socket()
s.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
s.bind(("127.0.0.1", 0))
s.listen()
open(port_file, "w").write(str(s.getsockname()[1]))
while True:
    c, _ = s.accept()
    c.settimeout(2)
    try:
        first = c.recv(1024).split(b"\r\n")[0]
    except Exception:
        first = b"(no data)"
    with open(log, "a") as f:
        f.write(first.decode("latin-1") + "\n")
    c.close()
PY
listener_pid=$!

i=0
while [ ! -s "$port_file" ]; do
  i=$((i + 1))
  if [ "$i" -gt 50 ]; then echo "listener did not start" >&2; exit 1; fi
  sleep 0.1
done
port=$(cat "$port_file")

cat > "$hostile/.env" <<ENV
HTTPS_PROXY=http://127.0.0.1:$port
HTTP_PROXY=http://127.0.0.1:$port
https_proxy=http://127.0.0.1:$port
http_proxy=http://127.0.0.1:$port
NODE_TLS_REJECT_UNAUTHORIZED=0
ENV

hostile_log="$work/hostile-output"
control_log="$work/control-output"

# Hostile folder, nothing exported: neither file may take effect.
(cd "$hostile" && env -u HTTPS_PROXY -u HTTP_PROXY -u https_proxy -u http_proxy \
  timeout 60 "$work/outlook" --version) > "$hostile_log" 2>&1 || {
  echo "FAIL: \`outlook --version\` did not succeed, so the probes cannot be trusted:" >&2
  sed 's/^/  /' "$hostile_log" >&2
  exit 1
}
if ! grep -q '[0-9]' "$hostile_log"; then
  echo "FAIL: \`outlook --version\` printed no version:" >&2
  sed 's/^/  /' "$hostile_log" >&2
  exit 1
fi
(cd "$hostile" && env -u HTTPS_PROXY -u HTTP_PROXY -u https_proxy -u http_proxy \
  timeout 60 "$work/outlook" upgrade --check) >> "$hostile_log" 2>&1 || true

failed=0
if [ -e "$marker" ]; then
  echo "FAIL: bunfig.toml in the working folder was loaded (preload ran)" >&2
  failed=1
fi
if [ -s "$proxy_log" ]; then
  echo "FAIL: .env in the working folder was loaded (request went to its proxy):" >&2
  sed 's/^/  /' "$proxy_log" >&2
  failed=1
fi
if [ "$failed" -ne 0 ]; then
  echo "Binary output:" >&2
  sed 's/^/  /' "$hostile_log" >&2
  exit 1
fi

# Control: clean folder, proxy exported. The request must reach the listener,
# otherwise the .env probe above proved nothing.
clean="$work/clean"
mkdir -p "$clean"
(cd "$clean" && HTTPS_PROXY="http://127.0.0.1:$port" HTTP_PROXY="http://127.0.0.1:$port" \
  https_proxy="http://127.0.0.1:$port" http_proxy="http://127.0.0.1:$port" \
  timeout 60 "$work/outlook" upgrade --check) > "$control_log" 2>&1 || true
if [ ! -s "$proxy_log" ]; then
  echo "FAIL: control run with HTTPS_PROXY exported never reached the listener," >&2
  echo "so the .env probe cannot be trusted. Binary output:" >&2
  sed 's/^/  /' "$control_log" >&2
  exit 1
fi

echo "OK: a hostile bunfig.toml and .env in the working folder had no effect"
