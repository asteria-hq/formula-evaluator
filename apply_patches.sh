#!/bin/sh
# Apply patches/*.patch to the `formulas` package installed for PYTHON (default: python).
# Skips a patch already applied, and fails when one does not apply cleanly, so a version
# bump cannot drop one silently.
set -eu

python="${PYTHON:-python}"
here="$(cd "$(dirname "$0")" && pwd)"
site="$("$python" -c 'import formulas, os; print(os.path.dirname(os.path.dirname(formulas.__file__)))')"

try() {
    patch --dry-run --batch --silent --strip=1 --directory="$site" --input="$1" "$2" >/dev/null 2>&1
}

for p in "$here"/patches/*.patch; do
    # Forward first: a reverse dry-run is unreliable in some patch builds, and checking it
    # second means a wrong answer can only fail the script, never skip a patch.
    if try "$p" --forward; then
        patch --batch --forward --strip=1 --directory="$site" --input="$p"
    elif try "$p" --reverse; then
        echo "already applied: $(basename "$p")"
    else
        echo "does not apply to the installed formulas: $(basename "$p")" >&2
        exit 1
    fi
done
