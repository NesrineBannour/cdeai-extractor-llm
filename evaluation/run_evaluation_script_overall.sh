#!/bin/bash

json="$1"
goldfile="$2"
PREDDIR="$3"
OUTDIR="$4"
evalmode="$5"

mkdir -p "$OUTDIR"

for file in "$PREDDIR"*.xlsx; do
    [ -f "$file" ] || continue
    uv run python evaluate_results.py "$goldfile" "$file" -o "$OUTDIR" --variables-json "$json" --eval-mode "$evalmode"
done