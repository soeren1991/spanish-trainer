#!/bin/sh
# Publish a web update: bumps the version, rebuilds update/www.zip and update/version.json.
# The Android app picks it up on its own; the web app gets it through the service worker.
set -e
cd "$(dirname "$0")"
V=$(grep -o "const APP_VERSION = 'v[0-9]*'" index.html | grep -o '[0-9]*')
mkdir -p update
rm -f update/www.zip
zip -q -X update/www.zip index.html manifest.webmanifest icon-*.png
printf '{"version":"v%s"}\n' "$V" > update/version.json
sed -i "s/spanish-trainer-v[0-9]*/spanish-trainer-v$V/" sw.js
echo "Release v$V ready: commit and push"
