#!/bin/bash
# Ask Inky for macOS: build "Ask Inky.app" on a Mac (Apple Silicon or Intel). No Developer ID needed.
# (P18 W424 2.2.0; P18 W626 2.2.3: app icon is required, Vision framework, build folder outside synced folders,
#  strict signature check of the UNPACKED zip, old app kept until the new one is verified;
#  P18 W628 2.2.4: ScreenCaptureKit weak-linked (window picker from macOS 14 on, app still starts on macOS 12).)
# Run from the folder "AskInky" (one folder for Windows and Mac):   bash mac/AskInkyMac/build-mac.sh
# Needs: macOS 12 or newer, Apple's Command Line Tools (for swiftc; the script tells you how to install them),
#        internet on the first run only if no .NET 10 SDK is installed (installed ONLY into ./.dotnet).
# Result: ~/Applications/Ask Inky.app (started at the end) and Ask-Inky-<version>-macOS-arm64.zip (x64 on Intel) for other Macs.
# Options (environment): ASKINKY_BUILD_DIR=<folder> (default ~/RedInkBuild/AskInky-<version>, must not be synced),
#                        ASKINKY_NO_INSTALL=1 (build and check only, do not install or start).
set -euo pipefail
cd "$(dirname "$0")/.."
ROOT="$(pwd)"
APP_NAME="Ask Inky"
case "$(uname -m)" in arm64) RID=osx-arm64; ARCH=arm64 ;; x86_64) RID=osx-x64; ARCH=x86_64 ;; *) echo "Unknown processor $(uname -m)"; exit 1 ;; esac
fail() { echo "BUILD FAILED: $*" >&2; exit 1; }

# 0. One version everywhere (Info.plist, core project, client id in HelperApi.cs).
PB=/usr/libexec/PlistBuddy
VERSION="$("$PB" -c 'Print :CFBundleShortVersionString' AskInkyMac/Info.plist)"
[ "$("$PB" -c 'Print :CFBundleVersion' AskInkyMac/Info.plist)" = "$VERSION" ] || fail "CFBundleVersion differs from CFBundleShortVersionString"
grep -q "<Version>$VERSION</Version>" AskInky.Mac.Core/AskInky.Mac.Core.csproj || fail "core project version is not $VERSION"
grep -q "ClientVersion = \"$VERSION\"" AskInky.Mac.Core/HelperApi.cs || fail "HelperApi.ClientVersion is not $VERSION"
echo "Ask Inky $VERSION ($ARCH)"

# Build folder OUTSIDE synced folders (iCloud, OneDrive, Dropbox add Finder data that breaks the signature).
OUT="${ASKINKY_BUILD_DIR:-$HOME/RedInkBuild/AskInky-$VERSION}"
case "$OUT" in
  *"/Library/Mobile Documents/"*|*"/Library/CloudStorage/"*|*"/OneDrive"*|*"/Dropbox"*|*"/iCloud"*)
    fail "build folder $OUT is inside a synced folder; set ASKINKY_BUILD_DIR to a local folder" ;;
esac

# 1. Swift compiler (Apple Command Line Tools).
if ! xcrun --find swiftc >/dev/null 2>&1; then
  echo "The Apple Command Line Tools are missing. A window opens now: click 'Install', wait until it is done,"
  echo "then run this script again."
  xcode-select --install || true
  exit 1
fi
for tool in iconutil codesign ditto; do command -v "$tool" >/dev/null 2>&1 || fail "$tool is missing"; done

# 2. .NET 10 SDK: use an installed one, otherwise install it ONLY into ./.dotnet (Microsoft's official script).
# W628b: an installed SDK that is not on PATH (e.g. /usr/local/share/dotnet, ~/.dotnet) is added to PATH.
for d in /usr/local/share/dotnet "$HOME/.dotnet" /opt/homebrew/share/dotnet; do
  if ! command -v dotnet >/dev/null 2>&1 && [ -x "$d/dotnet" ]; then export PATH="$d:$PATH"; fi
done
# 2.2.19 W994 (DARO UID 2427, BUG-16861): the embedded .NET runtime must be at least the minimum named in the core
# project (security release); an SDK is used only if the runtime it bundles is at least that version.
MIN_RUNTIME="$(sed -n 's:.*<RedInkMinimumDotnetRuntime>\([0-9.]*\)</RedInkMinimumDotnetRuntime>.*:\1:p' AskInky.Mac.Core/AskInky.Mac.Core.csproj | head -n 1)"
[ -n "$MIN_RUNTIME" ] || fail "RedInkMinimumDotnetRuntime missing in the core project"
ver_ge() { awk -v a="$1" -v b="$2" 'BEGIN { n = split(a, x, "."); m = split(b, y, "."); k = (n > m ? n : m);
  for (i = 1; i <= k; i++) { p = x[i] + 0; q = y[i] + 0; if (p > q) exit 0; if (p < q) exit 1 } exit 0 }'; }
bundled_runtime() {   # runtime bundled with the newest .NET 10 SDK of the given dotnet (the one 'dotnet' uses)
  local line ver dir
  line="$("$1" --list-sdks 2>/dev/null | grep '^10\.' | tail -n 1)" || return 0
  [ -n "$line" ] || return 0
  ver="${line%% *}"; dir="${line#*[}"; dir="${dir%]}"
  sed -n 's:.*<BundledNETCoreAppPackageVersion>\([0-9.]*\)</BundledNETCoreAppPackageVersion>.*:\1:p' "$dir/$ver/Microsoft.NETCoreSdk.BundledVersions.props" 2>/dev/null | head -n 1
}
DOTNET=""
for cand in dotnet "$ROOT/.dotnet/dotnet"; do
  if command -v "$cand" >/dev/null 2>&1; then
    BR="$(bundled_runtime "$cand")"
    if [ -n "$BR" ] && ver_ge "$BR" "$MIN_RUNTIME"; then DOTNET="$cand"; break; fi
    [ -n "$BR" ] && echo "The .NET SDK in $(command -v "$cand") bundles runtime $BR, older than $MIN_RUNTIME: not used."
  fi
done
if [ -z "$DOTNET" ]; then
  echo "Installing the current .NET 10 SDK into $ROOT/.dotnet (only this folder) ..."
  curl -fsSL https://dot.net/v1/dotnet-install.sh -o "$ROOT/.dotnet-install.sh"
  bash "$ROOT/.dotnet-install.sh" --channel 10.0 --install-dir "$ROOT/.dotnet" --no-path
  DOTNET="$ROOT/.dotnet/dotnet"
  BR="$(bundled_runtime "$DOTNET")"
  { [ -n "$BR" ] && ver_ge "$BR" "$MIN_RUNTIME"; } || fail ".NET SDK runtime ${BR:-unknown} is older than $MIN_RUNTIME"
fi
echo ".NET SDK runtime $BR (minimum $MIN_RUNTIME)"
export DOTNET_CLI_TELEMETRY_OPTOUT=1 DOTNET_NOLOGO=1

# 3. Self-tests on THIS Mac (all three must pass, else the build stops; 3/3 runs after step 5): folder protection and the Ask Inky core.
echo "Self-test 1/3 (folder protection) ..."
"$DOTNET" run -c Release --project ../Lesedienst.Tests
echo "Self-test 2/3 (Ask Inky core) ..."
"$DOTNET" run -c Release --project AskInky.Mac.Tests
echo "Self-tests 1-2 passed."

# 4. The core program (self-contained: nothing else needs to be installed for running it).
rm -rf "$OUT" && mkdir -p "$OUT"
"$DOTNET" publish AskInky.Mac.Core -c Release -r "$RID" --self-contained true -p:PublishSingleFile=true -o "$OUT/core"
# 2.2.19 W994 (BUG-16861): the runtime pack embedded in the core must be at least the minimum.
DEPS="AskInky.Mac.Core/obj/Release/net10.0/$RID/askinky-core.deps.json"
[ -f "$DEPS" ] || fail "runtime check: $DEPS missing"
EMBEDDED="$(grep -o "\"runtimepack\.Microsoft\.NETCore\.App\.Runtime\.$RID/[0-9.]*\"" "$DEPS" | head -n 1 | sed 's:.*/\([0-9.]*\)":\1:')"
{ [ -n "$EMBEDDED" ] && ver_ge "$EMBEDDED" "$MIN_RUNTIME"; } || fail "runtime check: embedded .NET runtime ${EMBEDDED:-unknown} is older than $MIN_RUNTIME"
echo "Embedded .NET runtime $EMBEDDED"

# 5. The native shell (menu bar, Services, question window, local screen text with Apple Vision).
echo "Compiling the Swift shell ..."
xcrun swiftc -O -swift-version 5 -parse-as-library -target "$ARCH-apple-macos12.0" \
  -framework AppKit -framework Carbon -framework ApplicationServices -framework Vision \
  -Xlinker -weak_framework -Xlinker ScreenCaptureKit \
  -o "$OUT/AskInky" AskInkyMac/AskInky.swift

# 5b. 2.2.15 W951: dictation typing rules of the compiled shell (fake keyboard: no window, no keystroke, no network).
echo "Self-test 3/3 (dictation typing rules) ..."
"$OUT/AskInky" --dictation-selftest || fail "dictation self-test failed (see the FAIL lines above)"

# 6. App bundle. The app icon is REQUIRED (Red Ink dragon, 10 sizes incl. Retina, prepared in AskInky.iconset).
APP="$OUT/$APP_NAME.app"
mkdir -p "$APP/Contents/MacOS" "$APP/Contents/Resources"
cp "$OUT/AskInky" "$APP/Contents/MacOS/AskInky"
cp "$OUT/core/askinky-core" "$APP/Contents/MacOS/askinky-core"
chmod +x "$APP/Contents/MacOS/AskInky" "$APP/Contents/MacOS/askinky-core"
cp AskInkyMac/Info.plist "$APP/Contents/Info.plist"
cp AskInkyMac/StatusIcon.png "$APP/Contents/Resources/StatusIcon.png"
cp AskInkyMac/Logo.png "$APP/Contents/Resources/Logo.png"
cp -R AskInkyMac/Localization/*.lproj "$APP/Contents/Resources/"
for n in 16x16 16x16@2x 32x32 32x32@2x 128x128 128x128@2x 256x256 256x256@2x 512x512 512x512@2x; do
  [ -f "AskInkyMac/AskInky.iconset/icon_$n.png" ] || fail "AskInky.iconset/icon_$n.png is missing"
done
iconutil -c icns AskInkyMac/AskInky.iconset -o "$APP/Contents/Resources/AskInky.icns" || fail "iconutil could not build AskInky.icns"
[ -s "$APP/Contents/Resources/AskInky.icns" ] || fail "AskInky.icns is missing"

# 7. Ad-hoc signature (required on Apple Silicon; no Developer ID, no notarization).
#    Remove Finder data first, then sign the inner program, then the bundle, then check strictly.
xattr -cr "$APP"
codesign --force --sign - "$APP/Contents/MacOS/askinky-core"
codesign --force --sign - "$APP"
codesign --verify --deep --strict --verbose=2 "$APP"

# 8. Zip for other Macs, then check the UNPACKED copy exactly as a user gets it.
case "$ARCH" in arm64) ZIP_ARCH=arm64 ;; *) ZIP_ARCH=x64 ;; esac
# Fixed result name (W626b): Alles-signieren on DARO's PC recognises exactly this name.
ZIP="$OUT/Ask-Inky-$VERSION-macOS-$ZIP_ARCH.zip"
(cd "$OUT" && ditto -c -k --keepParent "$APP_NAME.app" "$(basename "$ZIP")")
CHECK="$(mktemp -d)"
ditto -x -k "$ZIP" "$CHECK"
codesign --verify --deep --strict --verbose=2 "$CHECK/$APP_NAME.app" || fail "signature of the unpacked zip is not valid"
[ -s "$CHECK/$APP_NAME.app/Contents/Resources/AskInky.icns" ] || fail "unpacked zip has no AskInky.icns"
[ "$("$PB" -c 'Print :CFBundleShortVersionString' "$CHECK/$APP_NAME.app/Contents/Info.plist")" = "$VERSION" ] || fail "unpacked zip has a wrong version"
rm -rf "$CHECK"
mkdir -p "$ROOT/out" && cp "$ZIP" "$ROOT/out/$(basename "$ZIP")"
echo "Zip checked: $ZIP"
shasum -a 256 "$ZIP"

if [ "${ASKINKY_NO_INSTALL:-0}" = "1" ]; then echo "Not installed (ASKINKY_NO_INSTALL=1)."; exit 0; fi

# 9. Replace an older Ask Inky or "Red Ink Lesedienst" (W415) on this Mac. Settings and released folders stay.
#    The old app is kept until the new copy passes the signature check (then removed; otherwise put back).
osascript -e 'tell application "Ask Inky" to quit' >/dev/null 2>&1 || true
pkill -x AskInky >/dev/null 2>&1 || true
launchctl bootout "gui/$(id -u)/ai.redink.lesedienst" >/dev/null 2>&1 || true
rm -rf "$HOME/Applications/Red Ink Lesedienst.app"
mkdir -p "$HOME/Applications"
TARGET="$HOME/Applications/$APP_NAME.app"
BACKUP="$HOME/Applications/.$APP_NAME.previous.app"
rm -rf "$BACKUP"
[ -d "$TARGET" ] && mv "$TARGET" "$BACKUP"
ditto "$APP" "$TARGET"
if codesign --verify --deep --strict "$TARGET" >/dev/null 2>&1; then
  rm -rf "$BACKUP"
else
  rm -rf "$TARGET"; [ -d "$BACKUP" ] && mv "$BACKUP" "$TARGET"
  fail "installed copy failed the signature check; the previous Ask Inky was put back"
fi

# 10. Make the Services entries known and start the app (first start: sign-in dialog).
/System/Library/CoreServices/pbs -update >/dev/null 2>&1 || true
open "$TARGET"
echo
echo "Done: $TARGET ($VERSION)"
echo "Ask Inky is in the menu bar (top right). Select text in any app > Control-click > 'Ask Inky: ...'"
echo "(directly or under 'Services', depending on the app)."
