#!/bin/sh
# Produce small, full-resolution copies for the reader, without touching the PNG masters.
set -eu
cd "$(dirname "$0")/../episodes/00-ang-nawawalang-daan"
mkdir -p web
for file in panels/*.png; do
    name=$(basename "$file" .png)
    magick "$file" -strip -quality 88 -define webp:method=6 "web/$name.webp"
done
