#!/bin/bash
# "Install DocPilot.app"'s program. The release ZIP (tools/package_mac.py)
# holds this installer with DocPilot.app inside its Resources. It copies the
# app to /Applications, seals it for this Mac and opens it.
# DOCPILOT_UNATTENDED=1: no dialogs, does not open the app (used by the build test).
set -u
SELF="$(cd "$(dirname "$0")/.." && pwd)"
PAYLOAD="$SELF/Resources/DocPilot.app"
DEST="/Applications/DocPilot.app"
QUIET="${DOCPILOT_UNATTENDED:-}"

say() { /usr/bin/osascript -e "button returned of (display dialog \"$1\" buttons $2 default button \"$3\" with title \"DocPilot\" with icon note)" 2>/dev/null; }
fail() {
    echo "Install failed: $1" >&2
    [ -z "$QUIET" ] && /usr/bin/osascript -e "display alert \"DocPilot was not installed\" message \"$1\" as critical" >/dev/null 2>&1
    exit 1
}

[ -x "$PAYLOAD/Contents/MacOS/DocPilot" ] || fail "The installer is incomplete. Download it again."
if [ -z "$QUIET" ]; then
    [ "$(say 'Install DocPilot in your Applications folder?' '{"Cancel", "Install"}' Install)" = "Install" ] || exit 0
fi

if /usr/bin/pgrep -f "$DEST/Contents/MacOS/DocPilot" >/dev/null; then
    [ -n "$QUIET" ] || say 'DocPilot is open. It will be closed now so the new version can be installed. Let any running job finish first, then click Continue.' '{"Continue"}' Continue >/dev/null
    /usr/bin/pkill -f "$DEST/Contents/MacOS/DocPilot"; sleep 2
fi

copy() {   # $1 = source, $2 = destination, $3 = owner; also run with the Mac password
    /bin/rm -rf "$2.new" && /usr/bin/ditto "$1" "$2.new" && /bin/rm -rf "$2" &&
    /bin/mv "$2.new" "$2" && /usr/sbin/chown -R "$3" "$2"
}
if [ -w /Applications ] && { [ ! -e "$DEST" ] || [ -O "$DEST" ]; }; then
    copy "$PAYLOAD" "$DEST" "$(id -un)" || fail "Could not copy DocPilot into Applications. Check the free space and try again."
else
    /usr/bin/osascript - "$PAYLOAD" "$DEST" "$(id -un)" <<'A' || fail "DocPilot was not copied into Applications (no password given, or the copy failed)."
on run argv
    set s to quoted form of item 1 of argv
    set d to quoted form of item 2 of argv
    set n to quoted form of (item 2 of argv & ".new")
    do shell script "/bin/rm -rf " & n & " && /usr/bin/ditto " & s & " " & n & " && /bin/rm -rf " & d & " && /bin/mv " & n & " " & d & " && /usr/sbin/chown -R " & quoted form of item 3 of argv & " " & d with prompt "DocPilot needs your Mac password to install in Applications." with administrator privileges
end run
A
fi

# The PW artwork was added after the app was built, so seal it again here;
# without that macOS calls the app damaged and forgets its Word permission.
/usr/bin/xattr -cr "$DEST" 2>/dev/null
/usr/bin/codesign --force --sign - "$DEST" >/dev/null 2>&1 || echo "note: the app could not be sealed" >&2

echo "Installed $DEST"
[ -n "$QUIET" ] && exit 0
/usr/bin/open "$DEST"
say 'DocPilot is installed and is opening now.\n\nNext time, open it from Launchpad or the Applications folder. You can delete this installer and the ZIP.\n\nIf macOS asks to let DocPilot control Microsoft Word, click Allow.' '{"OK"}' OK >/dev/null
exit 0
