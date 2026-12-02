#!/bin/bash

DIR1="$1"
DIR2="$2"
OUTDIR="$3"

mkdir -p "$OUTDIR"

for file1 in "$DIR1"*.xlsx; do
    [ -f "$file1" ] || continue

    filename=$(basename "$file1")
    file2="$DIR2$filename"
    output="$OUTDIR$filename"

    if [ -f "$file2" ]; then
        echo "Merging: $file1 + $file2"
        uv run python merge_bndmr_gluco_files.py "$file1" "$file2" -o "$output"
    else
        echo "SKIP: $filename absent de $DIR2"
    fi
done