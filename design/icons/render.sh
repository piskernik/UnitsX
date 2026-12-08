#!/bin/sh
# Rendert die Icons aus design/icons/*.svg nach assets/*.png (macOS).
#
# - SVG-Rendering über Quick Look (WebKit), da ImageMagicks eigener SVG-Renderer
#   Pfade mit Bögen/Linien nicht zeichnet.
# - Quick Look liefert einen weißen Hintergrund → die abgerundete Kachel wird per
#   ImageMagick-Maske freigestellt (Geometrie muss zu <rect> im SVG passen).
# Benötigt ImageMagick: brew install imagemagick
set -e
cd "$(dirname "$0")"
OUT=../../assets
TMP=$(mktemp -d)
trap 'rm -r "$TMP"' EXIT

# svg  maskengeometrie (bei 512 px: x0,y0 x1,y1 rx,ry)
master() {
  qlmanage -t -s 512 -o "$TMP" "$1" >/dev/null 2>&1
  magick "$TMP/$1.png" \
    \( -size 512x512 xc:none -fill white -draw "roundrectangle $2" \) \
    -compose CopyOpacity -composite "PNG32:$TMP/$1.master.png"
}

resize() { # svg größe ziel (relativ zu assets/)
  magick "$TMP/$1.master.png" -filter Lanczos -resize "$2x$2" "PNG32:$OUT/$3"
}

# viewBox 64, rect x=2 w=60 rx=13 → ×8
master unitsx.svg "17,17 494,494 103,103"
master edit.svg "17,17 494,494 103,103"
# viewBox 16, rect x=0 w=16 rx=3 → ×32
master unitsx-small.svg "1,1 510,510 95,95"
master edit-small.svg "1,1 510,510 95,95"

resize unitsx-small.svg 16 icon-16.png
for s in 32 64 80 128; do resize unitsx.svg "$s" "icon-$s.png"; done
resize unitsx.svg 80 logo.png

resize edit-small.svg 16 edit-16.png
for s in 32 80; do resize edit.svg "$s" "edit-$s.png"; done

# Store-Icon (Partner Center), nicht Teil des Add-ins
resize unitsx.svg 300 ../design/store/icon-300.png

echo "Icons nach assets/ und design/store/ geschrieben."
