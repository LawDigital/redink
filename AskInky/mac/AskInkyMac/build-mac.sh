#!/bin/bash
# P18 W424: build "Ask Inky.app" 2.2.0 on a Mac (Apple Silicon or Intel). No Developer ID needed.
# Run from the folder "AskInky" (P18 W472: one folder for Windows and Mac):   bash mac/AskInkyMac/build-mac.sh
# Needs: macOS 12 or newer, Apple's Command Line Tools (for swiftc; the script tells you how to install them),
#        internet on the first run only if no .NET 10 SDK is installed (installed ONLY into ./.dotnet).
# Result: ~/Applications/Ask Inky.app (started at the end) and out/Ask-Inky-mac.zip for other Macs of the same type.
set -euo pipefail
cd "$(dirname "$0")/.."
ROOT="$(pwd)"
APP_NAME="Ask Inky"
case "$(uname -m)" in arm64) RID=osx-arm64; ARCH=arm64 ;; x86_64) RID=osx-x64; ARCH=x86_64 ;; *) echo "Unknown processor $(uname -m)"; exit 1 ;; esac

# 1. Swift compiler (Apple Command Line Tools).
if ! xcrun --find swiftc >/dev/null 2>&1; then
  echo "The Apple Command Line Tools are missing. A window opens now: click 'Install', wait until it is done,"
  echo "then run this script again."
  xcode-select --install || true
  exit 1
fi

# 2. .NET 10 SDK (P18 W453): use an installed one, otherwise install it ONLY into ./.dotnet (Microsoft's official script).
if command -v dotnet >/dev/null 2>&1 && dotnet --list-sdks | grep -q '^10\.'; then
  DOTNET=dotnet
elif [ -x "$ROOT/.dotnet/dotnet" ]; then
  DOTNET="$ROOT/.dotnet/dotnet"
else
  echo "Installing the .NET 10 SDK into $ROOT/.dotnet (only this folder) ..."
  curl -fsSL https://dot.net/v1/dotnet-install.sh -o "$ROOT/.dotnet-install.sh"
  bash "$ROOT/.dotnet-install.sh" --channel 10.0 --install-dir "$ROOT/.dotnet" --no-path
  DOTNET="$ROOT/.dotnet/dotnet"
fi
export DOTNET_CLI_TELEMETRY_OPTOUT=1 DOTNET_NOLOGO=1

# 3. Self-tests on THIS Mac: folder protection (symbolic links, "..", ...) and the Ask Inky core (fake Helper).
echo "Self-test 1/2 (folder protection) ..."
"$DOTNET" run -c Release --project ../Lesedienst.Tests
echo "Self-test 2/2 (Ask Inky core) ..."
"$DOTNET" run -c Release --project AskInky.Mac.Tests
echo "Self-tests passed."

# 4. The core program (self-contained: nothing else needs to be installed for running it).
rm -rf out && mkdir -p out
"$DOTNET" publish AskInky.Mac.Core -c Release -r "$RID" --self-contained true -p:PublishSingleFile=true -o out/core

# 5. The native shell (menu bar, Services, question window).
echo "Compiling the Swift shell ..."
xcrun swiftc -O -swift-version 5 -parse-as-library -target "$ARCH-apple-macos12.0" -framework AppKit -framework Carbon -framework ApplicationServices \
  -o out/AskInky AskInkyMac/AskInky.swift

# 6. App bundle.
APP="out/$APP_NAME.app"
mkdir -p "$APP/Contents/MacOS" "$APP/Contents/Resources"
cp out/AskInky "$APP/Contents/MacOS/AskInky"
cp out/core/askinky-core "$APP/Contents/MacOS/askinky-core"
chmod +x "$APP/Contents/MacOS/AskInky" "$APP/Contents/MacOS/askinky-core"
cp AskInkyMac/Info.plist "$APP/Contents/Info.plist"
cp AskInkyMac/StatusIcon.png "$APP/Contents/Resources/StatusIcon.png"
cp -R AskInkyMac/Localization/*.lproj "$APP/Contents/Resources/"
# App icon from the Red Ink logo (optional; the app works without it).
ICONSET="out/AskInky.iconset"; mkdir -p "$ICONSET"
for s in 16 32 64 128 256 512; do
  sips -z $s $s AskInkyMac/AppIcon.png --out "$ICONSET/icon_${s}x${s}.png" >/dev/null 2>&1 || true
done
iconutil -c icns "$ICONSET" -o "$APP/Contents/Resources/AskInky.icns" >/dev/null 2>&1 || echo "(no app icon, not needed)"

# 7. Ad-hoc signature (required on Apple Silicon; no Developer ID, no notarization). Inner program first.
codesign --force --sign - "$APP/Contents/MacOS/askinky-core"
codesign --force --sign - "$APP"
codesign --verify --verbose "$APP"

# 8. Replace an older Ask Inky or "Red Ink Lesedienst" (W415) on this Mac. Settings and released folders stay.
osascript -e 'tell application "Ask Inky" to quit' >/dev/null 2>&1 || true
pkill -x AskInky >/dev/null 2>&1 || true
launchctl bootout "gui/$(id -u)/ai.redink.lesedienst" >/dev/null 2>&1 || true
rm -rf "$HOME/Applications/Red Ink Lesedienst.app"
mkdir -p "$HOME/Applications"
rm -rf "$HOME/Applications/$APP_NAME.app"
cp -R "$APP" "$HOME/Applications/"

# 9. Make the Services entries known and start the app (first start: sign-in dialog).
/System/Library/CoreServices/pbs -update >/dev/null 2>&1 || true
(cd out && ditto -c -k --keepParent "$APP_NAME.app" "Ask-Inky-mac.zip")
open "$HOME/Applications/$APP_NAME.app"
echo
echo "Done: $HOME/Applications/$APP_NAME.app"
echo "Ask Inky is in the menu bar (top right). Select text in any app > right-click > Services > 'Ask Inky: ...'."
