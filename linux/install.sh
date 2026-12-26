#!/usr/bin/env bash
set -euo pipefail
cd -- "$(dirname -- "$0")"
if [[ "$(uname -sm)" != "Linux x86_64" ]]; then
    echo 'Orbit Convert requires 64-bit Intel or AMD Linux.' >&2
    exit 1
fi
version=$(cat version.txt)
[[ "$version" =~ ^v[0-9]+\.[0-9]+\.[0-9]+$ ]] || exit 1
root="$HOME/.local/share/OrbitDesktop"
apps="$HOME/.local/share/applications"
if [[ -n "${XDG_DATA_HOME:-}" ]]; then apps="$XDG_DATA_HOME/applications"; fi
mkdir -p "$root/$version" "$apps"
install -m 755 OrbitCore "$root/$version/OrbitCore.next"
"$root/$version/OrbitCore.next" --self-test
mv -f "$root/$version/OrbitCore.next" "$root/$version/OrbitCore"
install -m 755 orbit-convert.sh "$root/orbit-convert"
install -m 644 orbit.png "$root/orbit.png"
printf '%s\n' "$version" > "$root/current.txt"
read -r -p 'Install future app updates automatically from GitHub? [y/N] ' answer || answer=n
case "$answer" in
    y|Y|yes|Yes|YES) touch "$root/automatic" ;;
    *) rm -f -- "$root/automatic" ;;
esac
entry="$apps/orbit-convert.desktop"
cat > "$entry" <<EOF
[Desktop Entry]
Type=Application
Name=Orbit Convert
Comment=Convert, compress or merge documents
Exec="$root/orbit-convert" %F
Icon=$root/orbit.png
Terminal=false
Categories=Office;Utility;
MimeType=application/pdf;application/vnd.openxmlformats-officedocument.wordprocessingml.document;application/msword;application/vnd.oasis.opendocument.text;application/rtf;text/rtf;text/plain;
EOF
if command -v update-desktop-database >/dev/null; then
    update-desktop-database "$apps" || true
fi
echo "Installed Orbit Convert $version. Open it from Applications or choose Open With in your file manager."
