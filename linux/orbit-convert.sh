#!/usr/bin/env bash
set -euo pipefail
root="$HOME/.local/share/OrbitDesktop"
version=$(cat "$root/current.txt")
[[ "$version" =~ ^v[0-9]+\.[0-9]+\.[0-9]+$ ]] || exit 1
exec "$root/$version/OrbitCore" "$@"
