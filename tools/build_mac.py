# -*- coding: utf-8 -*-
"""Build the Mac installers from Windows, end to end.

    python tools/build_mac.py              # push code, build on GitHub, download, package
    python tools/build_mac.py --run <id>   # package an earlier finished run

GitHub builds the app on real Macs from the mac-build branch of the public
repo. This script writes that branch from the files here: only the code the
app needs, without the usage-log address, and never the PW artwork. Your own
branch and uncommitted work are not touched. Finished ZIPs: dist_mac/.
"""
import argparse
import ast
import json
import os
import re
import shutil
import subprocess
import sys
import time

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
from backend.version import LABEL  # noqa: E402

REPO = "Niwas-Kumar/DocPilot"
CLONE = os.path.join(ROOT, "build_mac", "repo")
CODE = (".github/workflows/build-mac.yml", ".gitignore", "desktop_launcher.py", "docpilot.spec",
        "docpilot_mac.spec", "backend", "frontend/dist", "mac", "assets/fonts", "assets/fonts_mac",
        "assets/icon", "tools/package_mac.py", "tools/build_mac.py")
SECRET = re.compile(r'(USAGE_LOG_URL|USAGE_LOG_KEY) = (\(.*?\)|"[^"]*")', re.S)


def git(*args, **kw):
    return subprocess.run(["git", "-C", CLONE, *args], check=True, text=True, **kw)


def bare(source):
    """The same program without comments and docstrings: they name teachers and
    quote papers, which a public repo must not show."""
    tree = ast.parse(source)
    for node in ast.walk(tree):
        if isinstance(node, (ast.Module, ast.FunctionDef, ast.AsyncFunctionDef, ast.ClassDef)):
            if ast.get_docstring(node, clean=False) is not None:
                node.body = node.body[1:] or [ast.Pass()]
    text = ast.unparse(tree) + "\n"
    if ast.dump(ast.parse(text)) != ast.dump(tree):
        sys.exit("Removing the comments changed the code. Nothing was pushed.")
    return text


def export():
    """Write the code into the clone. Tests stay out: they quote real papers."""
    for item in CODE:
        dst = os.path.join(CLONE, item)
        if os.path.isdir(dst):
            shutil.rmtree(dst)
        src = os.path.join(ROOT, item)
        os.makedirs(os.path.dirname(dst), exist_ok=True)
        if os.path.isdir(src):
            shutil.copytree(src, dst, ignore=shutil.ignore_patterns("__pycache__", "test_*.py", "cli_test.py"))
        else:
            shutil.copyfile(src, dst)
    path = os.path.join(CLONE, "backend", "version.py")
    with open(path, encoding="utf-8-sig") as fh:
        text, count = SECRET.subn(r'\1 = ""', fh.read())
    if count != 2 or "script.google.com" in text:
        sys.exit("backend/version.py changed: the usage-log address was not removed. Nothing was pushed.")
    with open(path, "w", encoding="utf-8", newline="\n") as fh:
        fh.write(text)
    for folder, _, files in os.walk(os.path.join(CLONE, "backend")):
        for name in files:
            if name.endswith(".py"):
                path = os.path.join(folder, name)
                with open(path, encoding="utf-8-sig") as fh:
                    text = bare(fh.read())
                with open(path, "w", encoding="utf-8", newline="\n") as fh:
                    fh.write(text)


def push():
    if not os.path.isdir(os.path.join(CLONE, ".git")):
        os.makedirs(os.path.dirname(CLONE), exist_ok=True)
        subprocess.run(["git", "clone", "-q", f"https://github.com/{REPO}.git", CLONE], check=True)
        git("config", "core.autocrlf", "false")
        for key in ("user.name", "user.email"):
            value = subprocess.run(["git", "-C", ROOT, "config", key], capture_output=True, text=True).stdout.strip()
            git("config", key, value)
    git("fetch", "-q", "origin")
    git("checkout", "-q", "-B", "mac-build", "origin/mac-build")
    git("reset", "-q", "--hard", "origin/mac-build")
    export()
    git("add", "-A")
    git("commit", "-q", "--allow-empty", "-m", f"Mac build {LABEL}")
    git("push", "-q", "origin", "mac-build")
    return git("rev-parse", "HEAD", capture_output=True).stdout.strip()


def gh(*args):
    return subprocess.run(["gh", *args, "-R", REPO], check=True, capture_output=True, text=True).stdout


def wait_for(commit):
    for _ in range(30):
        runs = json.loads(gh("run", "list", "--commit", commit, "--json", "databaseId"))
        if runs:
            break
        time.sleep(4)
    else:
        sys.exit("GitHub did not start the build.")
    run = str(runs[0]["databaseId"])
    print(f"Building: https://github.com/{REPO}/actions/runs/{run}", flush=True)
    while True:
        state = json.loads(gh("run", "view", run, "--json", "status,conclusion"))
        if state["status"] == "completed":
            break
        time.sleep(30)
    if state["conclusion"] != "success":
        print(f"The run ended as {state['conclusion']}; packaging what was built and tested.")
    return run


def package(run):
    done = 0
    jobs = json.loads(gh("run", "view", run, "--json", "jobs"))["jobs"]
    for arch, label in (("apple", "Apple-chip"), ("intel", "Intel")):
        if not any(f"({arch}," in j["name"] and j["conclusion"] == "success" for j in jobs):
            print(f"{label}: this build failed - not packaged")
            continue
        folder = os.path.join(ROOT, "dist_mac", f"ci-{run}-{arch}")
        if not os.path.isdir(folder):
            gh("run", "download", run, "-n", f"DocPilot-mac-{arch}", "-D", folder)
        subprocess.run([sys.executable, os.path.join(ROOT, "tools", "package_mac.py"),
                        os.path.join(folder, "DocPilot_mac.tar.gz"), "--arch", label], check=True)
        done += 1
    return done


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--run")
    ap.add_argument("--push-only", action="store_true")
    args = ap.parse_args()
    if args.push_only:
        print(push())
        return
    if not package(args.run or wait_for(push())):
        sys.exit(1)


if __name__ == "__main__":
    main()
