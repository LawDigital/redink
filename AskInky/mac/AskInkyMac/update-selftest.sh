#!/bin/bash
# Ask Inky for macOS - self-test of the in-app update on THIS Mac (P18 W628). No network beyond 127.0.0.1.
# Usage:  bash mac/AskInkyMac/update-selftest.sh "<path to the freshly built Ask Inky.app>"
# Uses only a temporary folder: a copy of the built app as "installed" app, a fake newer version (same build, higher
# version number, ad-hoc signed again), a tiny local fake Helper (python3, 127.0.0.1) and its own settings folder
# (ASKINKY_DATA_DIR; interpreter: ASKINKY_TEST_PYTHON, default /usr/bin/python3). The real ~/Applications/Ask Inky.app, the real settings and the person's sign-in are not touched.
# Checks: refused tampered download; swap + rollback when the new version does not confirm its start; swap +
# confirmation + removal of the old version. Prints "[ok] <check>" / "[failed] <check>"; exit code 0 = all passed.
set -u
BUILT="${1:-}"
[ -d "$BUILT" ] || { echo "[failed] update-selftest: app not found: $BUILT"; exit 1; }
PB=/usr/libexec/PlistBuddy
# W628b: one fixed interpreter for the fake Helper and the JSON checks (Apple's; the PATH may prefer another Python).
PYTHON_BIN="${ASKINKY_TEST_PYTHON:-/usr/bin/python3}"
FAILS=0
ok() { echo "[ok] update-$1 ${2:-}"; }
bad() { echo "[failed] update-$1 ${2:-}"; FAILS=$((FAILS+1)); }
T="$(mktemp -d "${TMPDIR:-/tmp}/askinky-update-test.XXXXXX")"
HELPER_PID=""; DUMMY=""
cleanup() { [ -n "$HELPER_PID" ] && kill "$HELPER_PID" 2>/dev/null; [ -n "$DUMMY" ] && kill "$DUMMY" 2>/dev/null; rm -rf "$T"; }
trap cleanup EXIT
case "$(uname -m)" in arm64) ARCH=arm64 ;; *) ARCH=x64 ;; esac

V="$("$PB" -c 'Print :CFBundleShortVersionString' "$BUILT/Contents/Info.plist")"
IFS=. read -r MA MI PA <<< "$V"
V2="$MA.$MI.$((PA+90))"

# 1. installed copy, fake newer version (re-signed ad hoc like the real build), zip as published
mkdir -p "$T/Applications" "$T/new" "$T/srv" "$T/data"
APP="$T/Applications/Ask Inky.app"
ditto "$BUILT" "$APP"
ditto "$BUILT" "$T/new/Ask Inky.app"
"$PB" -c "Set :CFBundleShortVersionString $V2" -c "Set :CFBundleVersion $V2" "$T/new/Ask Inky.app/Contents/Info.plist"
codesign --force --sign - "$T/new/Ask Inky.app/Contents/MacOS/askinky-core" >/dev/null 2>&1
codesign --force --sign - "$T/new/Ask Inky.app" >/dev/null 2>&1
ZIPNAME="Ask-Inky-$V2-macOS-$ARCH.zip"
(cd "$T/new" && ditto -c -k --keepParent "Ask Inky.app" "$T/srv/$ZIPNAME")
SHA="$(shasum -a 256 "$T/srv/$ZIPNAME" | awk '{print $1}')"
SIZE="$(stat -f %z "$T/srv/$ZIPNAME")"
printf '{"format":"redink-askinky-mac-update/1","version":"%s","arch":"%s","fileName":"%s","sha256":"%s","size":%s,"downloadUrl":"/askinky/mac-download/%s"}' \
  "$V2" "$ARCH" "$ZIPNAME" "$SHA" "$SIZE" "$ZIPNAME" > "$T/srv/offer.json"

# 2. fake Helper on 127.0.0.1 (needs the device sign-in headers like the real one; "tamper" serves a changed file)
cat > "$T/fake_helper.py" <<'PY'
import http.server, os, sys
SRV = sys.argv[2]
class H(http.server.BaseHTTPRequestHandler):
    def log_message(self, *a): pass
    def do_GET(self):
        if self.headers.get('X-Device-Token') != 'selftest-token' or self.headers.get('X-User-Id') != 'selftest':
            return self._send(401, b'{"code":"AUTH_REQUIRED"}', 'application/json')
        if self.path.startswith('/askinky/mac-update.json'):
            return self._send(200, open(os.path.join(SRV, 'offer.json'), 'rb').read(), 'application/json')
        if self.path.startswith('/askinky/mac-download/'):
            name = os.path.basename(self.path)
            data = open(os.path.join(SRV, name), 'rb').read()
            if os.path.exists(os.path.join(SRV, 'tamper')):
                data = data[:-1] + bytes([data[-1] ^ 1])
            return self._send(200, data, 'application/zip')
        return self._send(404, b'{}', 'application/json')
    def _send(self, code, body, ctype):
        self.send_response(code); self.send_header('Content-Type', ctype); self.send_header('Content-Length', str(len(body)))
        self.end_headers(); self.wfile.write(body)
s = http.server.HTTPServer(('127.0.0.1', 0), H)
open(sys.argv[1], 'w').write(str(s.server_address[1]))
s.serve_forever()
PY
"$PYTHON_BIN" -I "$T/fake_helper.py" "$T/port" "$T/srv" >/dev/null 2>"$T/fake_helper.err" &
HELPER_PID=$!
for _ in $(seq 1 300); do [ -s "$T/port" ] && break; sleep 0.1; done
PORT="$(cat "$T/port" 2>/dev/null)"
[ -n "$PORT" ] && ok fake-helper "127.0.0.1:$PORT ($PYTHON_BIN)" || { bad fake-helper "$PYTHON_BIN did not start within 30 s: $(tr '\n' ' ' < "$T/fake_helper.err" | cut -c1-300)"; exit 1; }
printf '{"HelperUrl":"http://127.0.0.1:%s","CredentialOrigin":"http://127.0.0.1:%s","UserId":"selftest","DeviceToken":"selftest-token","LicenseUser":"selftest","StartAtLogin":false}' \
  "$PORT" "$PORT" > "$T/data/config.json"
export ASKINKY_DATA_DIR="$T/data" ASKINKY_LANG=de
jf() { "$PYTHON_BIN" -I -c 'import json,sys
try: d=json.loads(sys.stdin.read() or "{}")
except Exception: d={}
v=d.get(sys.argv[1]); print("" if v is None else (str(v).lower() if isinstance(v,bool) else v))' "$1"; }
core() { local c="$1"; shift; printf '%s' "$1" | "$APP/Contents/MacOS/askinky-core" "$c"; }
WORK="$T/data/updates/$V2"
appversion() { "$PB" -c 'Print :CFBundleShortVersionString' "$APP/Contents/Info.plist" 2>/dev/null; }
REQ_APP="\"appPath\":\"$APP\""

# 3. check: the newer version is offered
A="$(core update-check "{\"manual\":true,$REQ_APP}")"
[ "$(echo "$A" | jf available)" = "true" ] && [ "$(echo "$A" | jf version)" = "$V2" ] && ok check "$V -> $V2" || bad check "$A"

# 4. tampered download is refused, nothing installed
touch "$T/srv/tamper"
A="$(core update-install "{\"version\":\"$V2\",$REQ_APP}")"
[ "$(echo "$A" | jf code)" = "update.checksum" ] && [ ! -d "$WORK" ] && [ "$(appversion)" = "$V" ] && ok refuses-tampered-file || bad refuses-tampered-file "$A"
rm -f "$T/srv/tamper"

# 5. good download is staged (SHA-256, bundle id, version, codesign, architecture)
A="$(core update-install "{\"version\":\"$V2\",$REQ_APP}")"
[ "$(echo "$A" | jf staged)" = "true" ] && [ -d "$WORK/staged/Ask Inky.app" ] && ok staged || bad staged "$A"

wait_for() { local f="$1" n="$2"; for _ in $(seq 1 "$n"); do [ -e "$f" ] && return 0; sleep 1; done; return 1; }
apply() {
  sleep 300 & DUMMY=$!
  A="$(core update-apply "{\"version\":\"$V2\",$REQ_APP,\"pid\":$DUMMY,\"confirmSeconds\":$1,\"relaunch\":false}")"
  [ "$(echo "$A" | jf ok)" = "true" ] || { bad apply "$A"; return 1; }
  sleep 1
  [ "$(appversion)" = "$V" ] && ok waits-for-app-to-quit || bad waits-for-app-to-quit "swapped while the app was still running"
  kill "$DUMMY" 2>/dev/null; wait "$DUMMY" 2>/dev/null; DUMMY=""
}

# 6. rollback: the new version never confirms its start -> the previous version is put back
apply 5 && {
  if wait_for "$WORK/rolledback" 40; then
    [ "$(appversion)" = "$V" ] && codesign --verify --deep --strict "$APP" 2>/dev/null && [ ! -d "$T/Applications/.Ask Inky.update-backup.app" ] \
      && ok rollback "previous version back after no start" || bad rollback "app $(appversion), backup left?"
    A="$(core update-confirm "{$REQ_APP}")"
    [ "$(echo "$A" | jf rolledBack)" = "$V2" ] && ok rollback-reported "$(echo "$A" | jf reason)" || bad rollback-reported "$A"
  else bad rollback "no result after 40 s: $(tail -3 "$WORK/update.log" 2>/dev/null | tr '\n' ' ')"; fi
}

# 7. success: swap, the new version confirms, the previous version is removed
apply 60 && {
  for _ in $(seq 1 30); do [ "$(appversion)" = "$V2" ] && break; sleep 1; done
  [ "$(appversion)" = "$V2" ] && ok swapped "$V2 in place" || bad swapped "still $(appversion): $(tail -3 "$WORK/update.log" 2>/dev/null | tr '\n' ' ')"
  [ -d "$T/Applications/.Ask Inky.update-backup.app" ] && ok previous-kept-until-confirmed || bad previous-kept-until-confirmed ""
  A="$(core update-confirm "{$REQ_APP}")"   # what the new app does first at its start
  [ "$(echo "$A" | jf updated)" = "$V2" ] && ok confirmed || bad confirmed "$A"
  if wait_for "$WORK/done" 15; then
    [ ! -d "$T/Applications/.Ask Inky.update-backup.app" ] && ok previous-removed || bad previous-removed ""
  else bad done "$(tail -3 "$WORK/update.log" 2>/dev/null | tr '\n' ' ')"; fi
  codesign --verify --deep --strict "$APP" 2>/dev/null && ok installed-signature-valid || bad installed-signature-valid ""
  # Honest Gatekeeper check: the app downloaded the file itself, so macOS has no quarantine mark on it.
  if xattr -r "$APP" 2>/dev/null | grep -q com.apple.quarantine; then echo "[info] update-quarantine: set (macOS asks once like after a browser download)"
  else echo "[info] update-quarantine: none (macOS does not ask again; trust from signed manifest + SHA-256)"; fi
}
[ -z "$(ls -A "$T/Applications" 2>/dev/null | grep -v '^Ask Inky.app$')" ] && ok no-leftovers || bad no-leftovers "$(ls -A "$T/Applications")"
echo "update-selftest: $FAILS failed"
[ $FAILS -eq 0 ]
