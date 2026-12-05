#!/usr/bin/env bash
# Validate an .xlsx file with Microsoft's Open XML SDK validator (no Docker needed).
# The validator is fetched once by npx from the npm registry (pinned version) and cached.
#
# Usage:   ./validate.sh <file.xlsx> [OfficeVersion ...]
# Versions: Office2007 Office2010 Office2013 Office2016 Office2019 Office2021 Microsoft365
# Default:  Office2007 Office2013 Microsoft365
# Exit:     0 valid for all versions, 1 invalid, 2 usage or tool error
set -uo pipefail

VALIDATOR="@xarsh/ooxml-validator@0.4.0"

if [ $# -lt 1 ] || [ ! -f "$1" ]; then
  echo "Usage: $0 <file.xlsx> [OfficeVersion ...]" >&2
  exit 2
fi
FILE="$1"
shift
VERSIONS=("$@")
[ ${#VERSIONS[@]} -eq 0 ] && VERSIONS=(Office2007 Office2013 Microsoft365)

echo "Validating $FILE"
status=0
for version in "${VERSIONS[@]}"; do
  json="$(npx --yes "$VALIDATOR" "$FILE" --officeVersion "$version" 2>/tmp/validate-sh-stderr.$$)"
  if [ -z "$json" ]; then
    echo "  $version: validator could not run:" >&2
    sed 's/^/    /' /tmp/validate-sh-stderr.$$ >&2
    rm -f /tmp/validate-sh-stderr.$$
    exit 2
  fi
  rm -f /tmp/validate-sh-stderr.$$
  VERSION="$version" node -e '
    const r = JSON.parse(require("fs").readFileSync(0, "utf8"));
    const v = process.env.VERSION.padEnd(13);
    if (r.ok) {
      console.log(`  ${v} PASS`);
      process.exit(0);
    }
    console.log(`  ${v} FAIL  ${r.errors.length} error(s)`);
    r.errors.forEach((e, i) => {
      console.log(`    ${i + 1}. ${e.path || "(package)"}  [${e.errorType}]`);
      console.log(`       ${e.description}`);
      if (e.xPath) console.log(`       at ${e.xPath}`);
    });
    process.exit(1);
  ' <<<"$json" || status=1
done

if [ $status -eq 0 ]; then
  echo "Result: VALID"
else
  echo "Result: INVALID"
fi
exit $status
