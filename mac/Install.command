#!/bin/bash
set -euo pipefail
cd "$(dirname "$0")"
root="$HOME/Library/Application Support/OrbitDesktop"
app="$HOME/Applications/Orbit Convert.app"
v=$(cat version.txt)
[[ "$v" =~ ^v[0-9]+\.[0-9]+\.[0-9]+$ ]] || exit 1
mkdir -p "$HOME/Applications" "$root/$v"
cp OrbitCore "$root/$v/OrbitCore"
chmod 755 "$root/$v/OrbitCore"
if [[ ! -e "$app" ]]; then
 /usr/bin/osacompile -o "$app" Launcher.applescript
fi
printf '%s' "$v" > "$root/current.txt"
answer=$(osascript -e 'button returned of (display dialog "Automatically install Orbit Convert updates from GitHub?" buttons {"No", "Yes"} default button "Yes")')
if [[ "$answer" == Yes ]]; then
 touch "$root/automatic"
elif [[ -f "$root/automatic" ]]; then
 mv "$root/automatic" "$root/disabled"
fi
open "$app"
