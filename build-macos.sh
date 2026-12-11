#!/usr/bin/env bash
# Build the macOS app and its Velopack installer/update packages.
#   ./build-macos.sh <version> [release-notes.md] [dataverse_config.json]
# Output: Releases/ with LOAMonitoringTool-osx-<arch>-Setup.pkg, -Portable.zip,
# the .nupkg update package and releases.osx-<arch>.json.
set -euo pipefail
VERSION="${1:?version required, e.g. 1.0.29}"
NOTES="${2:-}"
CONFIG="${3:-}"
cd "$(dirname "$0")"

case "$(uname -m)" in
  arm64) CHANNEL="osx-arm64" ;;
  x86_64) CHANNEL="osx-x64" ;;
  *) echo "Unsupported Mac architecture $(uname -m)" >&2; exit 1 ;;
esac

# App icon (.icns) from the app's own logo.
rm -rf build/macicon && mkdir -p build/macicon/AppIcon.iconset
for size in 16 32 128 256 512; do
  sips -z $size $size web/app-icon.png --out "build/macicon/AppIcon.iconset/icon_${size}x${size}.png" >/dev/null
  double=$((size * 2))
  sips -z $double $double web/app-icon.png --out "build/macicon/AppIcon.iconset/icon_${size}x${size}@2x.png" >/dev/null
done
iconutil -c icns build/macicon/AppIcon.iconset -o build/macicon/AppIcon.icns

export LOA_MAC_ICON="$PWD/build/macicon/AppIcon.icns"
export LOA_APP_VERSION="$VERSION"
[ -n "$CONFIG" ] && export LOA_DATAVERSE_CONFIG="$CONFIG"
python3 -m PyInstaller --clean --noconfirm LOA-Monitoring-Tool.spec

APP="dist/LOA Monitoring Tool.app"
[ -x "$APP/Contents/MacOS/LOA-Monitoring-Tool" ] || { echo "Build did not produce $APP" >&2; exit 1; }

PACK_ARGS=(pack --packId LOAMonitoringTool --packVersion "$VERSION" --packDir "$APP"
  --mainExe LOA-Monitoring-Tool --packTitle "LOA Monitoring Tool" --packAuthors "Land Acquisition Team"
  --channel "$CHANNEL" --outputDir Releases --icon "$LOA_MAC_ICON")
[ -n "$NOTES" ] && PACK_ARGS+=(--releaseNotes "$NOTES")
vpk "${PACK_ARGS[@]}"
echo "Built $CHANNEL $VERSION into Releases/"
