# -*- coding: utf-8 -*-
"""GitHub Contents API 小工具：list / get / put。仅用标准库。"""
import base64
import json
import os
import sys
import urllib.parse
import urllib.request

REPO = os.environ.get("GH_REPO", "ZHIXIqwq/-")
TOKEN = os.environ["GH_TOKEN"]
API = "https://api.github.com"


def req(method, path, data=None):
    url = API + "/repos/" + REPO + path
    body = json.dumps(data).encode("utf-8") if data is not None else None
    r = urllib.request.Request(url, data=body, method=method)
    r.add_header("Authorization", "Bearer " + TOKEN)
    r.add_header("Accept", "application/vnd.github+json")
    r.add_header("User-Agent", "trae-agent")
    if body:
        r.add_header("Content-Type", "application/json")
    try:
        with urllib.request.urlopen(r) as resp:
            return json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        print("HTTP", e.code, e.read().decode("utf-8", "replace")[:400])
        raise


def q(p):
    return urllib.parse.quote(p, safe="/")


def tree():
    d = req("GET", "/git/trees/main?recursive=1")
    for it in d.get("tree", []):
        print("%-10s %9s  %s" % (it["type"], it.get("size", ""), it["path"]))


def getsha(p):
    try:
        d = req("GET", "/contents/" + q(p) + "?ref=main")
        if isinstance(d, list):
            return None
        return d.get("sha")
    except Exception:
        return None


def put(local, remote, msg):
    data = open(local, "rb").read()
    payload = {
        "message": msg,
        "content": base64.b64encode(data).decode("ascii"),
        "branch": "main",
    }
    sha = getsha(remote)
    if sha:
        payload["sha"] = sha
    d = req("PUT", "/contents/" + q(remote), payload)
    print("OK", remote, len(data), "bytes", "update" if sha else "create")
    return d


if __name__ == "__main__":
    cmd = sys.argv[1]
    if cmd == "tree":
        tree()
    elif cmd == "getsha":
        print(getsha(sys.argv[2]))
