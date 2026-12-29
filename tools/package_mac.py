# -*- coding: utf-8 -*-
"""Turn the Mac app built on GitHub into the ZIP people install from.

    python tools/package_mac.py dist_mac/ci/DocPilot_mac.tar.gz

Runs on the release machine (Windows is fine) because the PW artwork, the Word
templates and the usage-log address are only here and never go to GitHub; it
adds them. --test (used by the build itself) packs without them.

ZIP:  Install DocPilot.app              mac/installer.sh
        Contents/Resources/DocPilot.app the app; also what the in-app update takes
"""
import argparse
import hashlib
import json
import os
import plistlib
import stat
import sys
import tarfile
import time
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
from backend import version  # noqa: E402

PRIVATE = ("cover", "dea", "hindi_ca", "template", "templates")
INSTALLER = "Install DocPilot.app"
APP = f"{INSTALLER}/Contents/Resources/DocPilot.app"
DIR, FILE, PROGRAM = stat.S_IFDIR | 0o755, stat.S_IFREG | 0o644, stat.S_IFREG | 0o755


def private_files():
    """{path under assets/: file here}; leaves out backups and Word lock files."""
    out = {}
    for top in PRIVATE:
        for folder, dirs, files in os.walk(os.path.join(ROOT, "assets", top)):
            dirs[:] = [d for d in dirs if not d.startswith(("_backup", "__"))]
            for f in files:
                if not f.startswith(("~$", ".")):
                    path = os.path.join(folder, f)
                    out[os.path.relpath(path, os.path.join(ROOT, "assets")).replace(os.sep, "/")] = path
    return out


def blank_artwork():
    """Plain grey pictures and pages in the sizes of the PW ones, so the build
    can run whole jobs on a real Mac without the real artwork."""
    import io
    import fitz
    from PIL import Image
    out = {}
    with open(os.path.join(ROOT, "mac", "test_artwork_sizes.json")) as fh:
        for name, size in json.load(fh).items():
            buf = io.BytesIO()
            png = name.endswith(".png")
            Image.new("RGBA" if png else "RGB", size, (200, 200, 200, 90) if png else (245, 245, 245)).save(
                buf, "PNG" if png else "JPEG")
            out[name] = buf.getvalue()
    doc = fitz.open()
    doc.new_page(width=612, height=792)
    out["template/promo_last_page.pdf"] = doc.tobytes()
    return out


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("tar")
    ap.add_argument("--test", action="store_true")
    ap.add_argument("--arch", default="Apple-chip", choices=("Apple-chip", "Intel"))
    ap.add_argument("--out", default=os.path.join(ROOT, "dist_mac"))
    args = ap.parse_args()

    private = {} if args.test else private_files()
    if not args.test and not all(any(k.startswith(t + "/") for k in private) for t in PRIVATE):
        sys.exit(f"The PW artwork is not complete under assets/ ({', '.join(PRIVATE)}).")
    os.makedirs(args.out, exist_ok=True)
    target = os.path.join(args.out, f"DocPilot-Mac-{args.arch}-{version.LABEL}{'-TEST' if args.test else ''}.zip")

    with tarfile.open(args.tar) as tar, zipfile.ZipFile(target + ".tmp", "w") as z:
        def put(name, mode, data=b""):
            info = zipfile.ZipInfo(name + ("/" if stat.S_ISDIR(mode) else ""), time.localtime()[:6])
            info.create_system = 3                      # Unix: keeps the mode bits and links
            info.external_attr = (mode << 16) | (0x10 if stat.S_ISDIR(mode) else 0)
            info.compress_type = zipfile.ZIP_STORED if stat.S_ISLNK(mode) else zipfile.ZIP_DEFLATED
            z.writestr(info, data)

        members = {m.name: m for m in tar if m.name.split("/")[0] == "DocPilot.app"}
        plist = plistlib.loads(tar.extractfile(members["DocPilot.app/Contents/Info.plist"]).read())
        if plist["CFBundleShortVersionString"] != version.VERSION:
            sys.exit(f"The build is {plist['CFBundleShortVersionString']} but backend/version.py says "
                     f"{version.VERSION} - build again.")
        icon = plist["CFBundleIconFile"]
        for folder in ("", "/Contents", "/Contents/MacOS", "/Contents/Resources"):
            put(INSTALLER + folder, DIR)
        put(INSTALLER + "/Contents/Info.plist", FILE, plistlib.dumps({
            "CFBundleName": "Install DocPilot", "CFBundleExecutable": "Install DocPilot",
            "CFBundleIdentifier": "live.pw.docpilot.installer", "CFBundlePackageType": "APPL",
            "CFBundleShortVersionString": version.VERSION, "CFBundleVersion": version.VERSION,
            "CFBundleIconFile": icon, "LSMinimumSystemVersion": "12.0",
            "NSHighResolutionCapable": True}))
        with open(os.path.join(ROOT, "mac", "installer.sh"), "rb") as fh:
            put(INSTALLER + "/Contents/MacOS/Install DocPilot", PROGRAM, fh.read().replace(b"\r\n", b"\n"))
        put(f"{INSTALLER}/Contents/Resources/{icon}", FILE,
            tar.extractfile(members[f"DocPilot.app/Contents/Resources/{icon}"]).read())

        for name, m in members.items():
            to = APP + name[len("DocPilot.app"):]
            if m.issym():
                put(to, stat.S_IFLNK | 0o755, m.linkname.encode())
            elif m.isdir():
                put(to, DIR)
            else:
                put(to, stat.S_IFREG | (m.mode & 0o777), tar.extractfile(m).read())

        assets = APP + "/Contents/Resources/assets"
        folders = {os.path.dirname(k) for k in private}
        folders |= {os.path.dirname(f) for f in folders if "/" in f}
        for folder in sorted(f for f in folders if f):
            put(f"{assets}/{folder}", DIR)
        for name, path in sorted(private.items()):
            with open(path, "rb") as fh:
                put(f"{assets}/{name}", FILE, fh.read())
        if args.test:                   # something added after the build, as in a real package
            for name, data in blank_artwork().items():
                put(f"{assets}/{name}", FILE, data)
        if private:
            put(assets + "/private.json", FILE, json.dumps({
                "usage_log_url": version.USAGE_LOG_URL, "usage_log_key": version.USAGE_LOG_KEY,
                "files": sorted(private)}, indent=1).encode())
    os.replace(target + ".tmp", target)

    sha = hashlib.sha256()
    with open(target, "rb") as fh:
        for chunk in iter(lambda: fh.read(1 << 20), b""):
            sha.update(chunk)
    print(f"{target}  ({os.path.getsize(target) / 1e6:.0f} MB, {len(private)} private files added)")
    if not args.test:
        key = "mac" if args.arch == "Apple-chip" else "mac_intel"
        print("\nUpload it to Drive (Anyone with the link can view) and add these lines to the\n"
              "update notice, leaving the Windows lines as they are:\n\n"
              f"mac_version: {version.VERSION}\n{key}_installer: <Drive link of the ZIP>\n"
              f"{key}_sha256: {sha.hexdigest()}")


if __name__ == "__main__":
    main()
