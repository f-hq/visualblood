#!/bin/sh
# Validate repository inputs. This check does not execute Visual Basic.
set -eu
for file in README.md AGENTS.md LICENSE docs/PLAN.md docs/TESTING.md docs/HANDOFF.md \
    docs/ENGINE.md docs/HOSTS.md tests/examples/hello.bas tests/examples/fibonacci.bas
do
    test -s "$file" || { echo "Missing $file" >&2; exit 1; }
done
for file in README.md AGENTS.md docs/*.md
do
    awk '{
        while (match($0, /\]\([^)]+\)/)) {
            path=substr($0, RSTART+2, RLENGTH-3)
            sub(/#.*/, "", path)
            if (length(path) && path !~ /^https?:/) print path
            $0=substr($0, RSTART+RLENGTH)
        }
    }' "$file" |
    while IFS= read -r path
    do
        test -f "$(dirname "$file")/$path" || { echo "$file links to missing $path" >&2; exit 1; }
    done
done
awk -F'["]' '
    NR == FNR && /RowText\("/ { name[++n]=$2; next }
    NR != FNR {
        sub(/\r$/, "")
        if (split($0, row, "[|]") != 3 || row[1] != name[++i] ||
            row[2] !~ /^[0-9]+$/ || seen[row[1]]++) bad=1
    }
    END {
        if (bad || n != 12 || i != n) { print "Probe labels or prediction rows differ"; exit 1 }
        print n " probe labels match predictions. No VBA executed."
    }
' tests/probes/VbaProbes.bas tests/probes/predicted.txt
