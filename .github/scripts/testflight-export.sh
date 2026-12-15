#!/bin/bash
# Use only in the deployment step. Keep Xcode logs, key and signing material off artifacts.
set -euo pipefail
umask 077
archive=${1:?archive required}
build=${2:?build number required}
destination=${3:?export or upload}
[[ "$destination" == export || "$destination" == upload ]] || exit 2
work=$(mktemp -d "$RUNNER_TEMP/testflight.XXXXXXXX")
trap 'rm -rf "$work"' EXIT
key="$work/AuthKey_$ASC_KEY_ID.p8"
printf '%s\n' "$ASC_PRIVATE_KEY" > "$key"
unset ASC_PRIVATE_KEY
python3 - "$archive" "$build" "$destination" "$work/ExportOptions.plist" <<'PY'
import os, plistlib, sys
from pathlib import Path
archive, build, destination, plist = sys.argv[1:]
info = plistlib.loads((Path(archive) / 'Info.plist').read_bytes())['ApplicationProperties']
if (info['CFBundleIdentifier'], info['CFBundleShortVersionString'], info['CFBundleVersion']) != ('com.lhrs.app', '0.1', build):
    sys.exit('Unexpected bundle, version or build')
Path(plist).write_bytes(plistlib.dumps(dict(method='app-store-connect', teamID=os.environ['APPLE_TEAM_ID'].strip(),
    destination=destination, signingStyle='automatic', manageAppVersionAndBuildNumber=True, uploadSymbols=True)))
PY
echo "Signing 0.1 ($build) for App Store Connect: $destination"
if ! xcodebuild -exportArchive -archivePath "$archive" -exportOptionsPlist "$work/ExportOptions.plist" \
    -exportPath "$work/export" -allowProvisioningUpdates -authenticationKeyPath "$key" \
    -authenticationKeyID "$ASC_KEY_ID" -authenticationKeyIssuerID "$ASC_ISSUER_ID" > "$work/xcode.log" 2>&1; then
    grep -Ei 'error:|^error |^.*validation failed|^.*ITMS-[0-9]+|^\*\* EXPORT FAILED' "$work/xcode.log" | tail -n 12 | cut -c1-350 || true
    echo '::error::App Store Connect signing or delivery failed'
    exit 1
fi
echo "Export succeeded: $destination"
