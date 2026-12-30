#!/usr/bin/env bash
set -euo pipefail

: "${RELEASE_TAG:?Release tag is required}"
: "${RELEASE_SHA:?Release commit is required}"

packages=(
  DesktopTestTool-windows-setup.exe
  DesktopTestTool-windows.zip
  DesktopTestTool-macos.zip
  DesktopTestTool-linux-amd64.deb
  DesktopTestTool-linux-arm64.deb
)
for package in "${packages[@]}"; do
  if [ ! -f "release-assets/$package" ] || [ ! -s "release-assets/$package" ]; then
    echo "Missing or empty release package: $package" >&2
    exit 1
  fi
done

(
  cd release-assets
  if command -v sha256sum >/dev/null 2>&1; then
    sha256sum "${packages[@]}" > SHA256SUMS.txt
  else
    shasum -a 256 "${packages[@]}" > SHA256SUMS.txt
  fi
)

# An existing version must identify the exact commit used for every package.
if git show-ref --verify --quiet "refs/tags/$RELEASE_TAG"; then
  if [ "$(git rev-parse "refs/tags/$RELEASE_TAG^{commit}")" != "$RELEASE_SHA" ]; then
    echo "Release tag $RELEASE_TAG points to a different commit" >&2
    exit 1
  fi
fi

gh release create "$RELEASE_TAG" \
  "${packages[@]/#/release-assets/}" \
  release-assets/SHA256SUMS.txt \
  --target "$RELEASE_SHA" \
  --title "Release $RELEASE_TAG" \
  --notes "Automated desktop release for Windows, macOS and Linux (amd64, arm64)."
