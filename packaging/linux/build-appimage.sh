#!/usr/bin/env bash
set -euo pipefail

if [[ $# -ne 5 ]]; then
    printf 'Usage: %s <publish-dir> <output-dir> <linuxdeploy> <appimagetool> <version>\n' "$0" >&2
    exit 2
fi

publish_dir=$(realpath "$1")
output_dir=$(realpath -m "$2")
linuxdeploy=$(realpath "$3")
appimagetool=$(realpath "$4")
version=$5

if [[ ! -x "$publish_dir/StepRecorder.Linux" ]]; then
    printf 'Published executable not found: %s\n' "$publish_dir/StepRecorder.Linux" >&2
    exit 1
fi

mkdir -p "$output_dir"
tmp_dir=$(mktemp -d)
trap 'rm -rf "$tmp_dir"' EXIT

appdir="$tmp_dir/StepRecorder.AppDir"
mkdir -p "$appdir/usr/bin" "$appdir/usr/share/applications" "$appdir/usr/share/icons/hicolor/scalable/apps"
cp -a "$publish_dir/." "$appdir/usr/bin/"
# This optional diagnostics provider requires a legacy LTTng library not shipped by current Ubuntu.
rm -f "$appdir/usr/bin/libcoreclrtraceptprovider.so"
install -m 0644 packaging/linux/step-recorder.desktop "$appdir/step-recorder.desktop"
install -m 0644 packaging/linux/step-recorder.desktop "$appdir/usr/share/applications/step-recorder.desktop"
install -m 0644 packaging/linux/step-recorder.svg "$appdir/step-recorder.svg"
install -m 0644 packaging/linux/step-recorder.svg "$appdir/usr/share/icons/hicolor/scalable/apps/step-recorder.svg"
mkdir -p "$appdir/usr/share/icons/hicolor/256x256/apps"
rsvg-convert --width 256 --height 256 \
    --output "$appdir/step-recorder.png" \
    "$appdir/step-recorder.svg"
install -m 0644 "$appdir/step-recorder.png" "$appdir/usr/share/icons/hicolor/256x256/apps/step-recorder.png"
install -m 0755 packaging/linux/AppRun "$appdir/AppRun"

linuxdeploy_args=(
    --appdir "$appdir"
    --executable "$appdir/usr/bin/StepRecorder.Linux"
    --desktop-file "$appdir/step-recorder.desktop"
    --icon-file "$appdir/step-recorder.svg"
)
while IFS= read -r -d '' library; do
    linuxdeploy_args+=(--library "$library")
done < <(find "$appdir/usr/bin" -type f -name '*.so*' -print0)

APPIMAGE_EXTRACT_AND_RUN=1 "$linuxdeploy" "${linuxdeploy_args[@]}"
install -m 0755 packaging/linux/AppRun "$appdir/AppRun"
chmod -R a+rX "$appdir"
chmod a+x "$appdir"

APPIMAGE_EXTRACT_AND_RUN=1 ARCH=x86_64 "$appimagetool" \
    --no-appstream \
    "$appdir" \
    "$output_dir/StepRecorder-${version}-x86_64.AppImage"
