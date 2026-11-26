"""Downloads ONLY what runtime.lock.json names, ONLY by name, and checks every byte of it.

    python tools/wording_proposer/fetch.py status                 what the lock names, and what is on disk (size and SHA-256 checked)
    python tools/wording_proposer/fetch.py get <id> [<id> ...]    download exactly these entries (the user said yes to each one), verify, never overwrite;
                                                                  the llama.cpp zip is unpacked into its own new folder after the check

The lock is the user's approval in writing: the exact URL (a revision, not "main"), the exact number of bytes and the SHA-256 of every file.  A file is written to `<name>.part`, hashed while it
streams, resumed with a Range request after a broken connection, and moved to its name only when size and hash equal the lock's - a wrong file is deleted, never kept.  Nothing downloaded is
executed here, `get` without a name does nothing, and a URL outside github.com / huggingface.co (https) is refused.  Only the FIRST url is held to that host rule: both sites send the download on to
their own CDN hosts, which is followed - the guarantee is the size and the SHA-256 checked before the move, never the host name.  The unpacked llama.cpp folder is compared with the zip file by file
(verify_unpacked), at unpack time and by llm_server at every start.  Standard library only.  The folders `runtime/` and `models/` are not in git."""
import argparse
import hashlib
import json
import os
import shutil
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
LOCK = os.path.join(HERE, "runtime.lock.json")
ALLOWED_HOSTS = ("github.com", "huggingface.co")
CHUNK = 1 << 20
WAIT = (5, 20, 60, 120, 300)              # seconds to wait before the next attempt after a failed one (a short loss of the network must not end a 2 GB download)


def load_lock(path=LOCK):
    with open(path, encoding="utf-8") as fh:
        lock = json.load(fh)
    if lock.get("format") != "wording_proposer.lock.v1":
        raise SystemExit(f"STOPPED - {path} is not a wording_proposer lock (format {lock.get('format')!r})")
    return lock


def entries(lock):
    """id -> (kind, entry); the runtime is listed under its own id"""
    out = {lock["runtime"]["id"]: ("runtime", lock["runtime"])}
    for m in lock["models"]:
        if m["id"] in out:
            raise SystemExit(f"STOPPED - the lock names {m['id']!r} twice")
        out[m["id"]] = ("model", m)
    return out


def folder(kind, entry, root=HERE):
    return os.path.join(root, "runtime" if kind == "runtime" else "models", entry["id"])


def sha256_file(path):
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for block in iter(lambda: fh.read(CHUNK), b""):
            h.update(block)
    return h.hexdigest()


def check_file(path, entry):
    """-> (ok, why not): the size first (cheap), then the SHA-256"""
    if not os.path.isfile(path):
        return False, "not there"
    size = os.path.getsize(path)
    if size != entry["bytes"]:
        return False, f"{size:,} bytes, the lock says {entry['bytes']:,}"
    got = sha256_file(path)
    return (got == entry["sha256"]), ("" if got == entry["sha256"] else f"sha256 {got[:16]}... is not the lock's {entry['sha256'][:16]}...")


def url_problem(url, allow_local=False):
    p = urllib.parse.urlparse(url)
    if allow_local and p.scheme == "http" and p.hostname in ("127.0.0.1", "localhost"):
        return None
    if p.scheme != "https" or p.hostname not in ALLOWED_HOSTS:
        return f"{url!r} is not an https URL of {' / '.join(ALLOWED_HOSTS)}"
    return None


def download(entry, dest, allow_local=False, retries=6, log=print):
    """stream entry['url'] to dest through dest + '.part' (resumed after a break), verify size and hash, move into place -> None, or the reason it failed (the part is deleted when it is wrong)"""
    bad = url_problem(entry["url"], allow_local)
    if bad:
        return bad
    part = dest + ".part"
    os.makedirs(os.path.dirname(dest), exist_ok=True)
    last = "no attempt"
    for attempt in range(1, retries + 1):
        have = os.path.getsize(part) if os.path.exists(part) else 0
        if have >= entry["bytes"]:                                 # a part that is already as long as the file: judge it, do not ask the server for bytes beyond the end
            ok, why = check_file(part, entry)
            if ok:
                os.replace(part, dest)
                return None
            os.remove(part)
            have = 0
        req = urllib.request.Request(entry["url"], headers={"User-Agent": "python-urllib"})
        if have:
            req.add_header("Range", f"bytes={have}-")
        try:
            with urllib.request.urlopen(req, timeout=60) as r:
                if have and r.status != 206:                      # the server ignored the Range request: start again, never append a whole file to a part
                    have = 0
                with open(part, "ab" if have else "wb") as fh:
                    done, logged = have, have // (64 * CHUNK)
                    for block in iter(lambda: r.read(CHUNK), b""):
                        fh.write(block)
                        done += len(block)
                        if done // (64 * CHUNK) != logged:
                            logged = done // (64 * CHUNK)
                            log(f"  {os.path.basename(dest)}: {done / 2**20:,.0f} of {entry['bytes'] / 2**20:,.0f} MiB")
        except (urllib.error.URLError, OSError) as e:
            last = f"attempt {attempt}: {e}"
            if attempt < retries:
                time.sleep(WAIT[min(attempt - 1, len(WAIT) - 1)])
            continue
        ok, why = check_file(part, entry)
        if ok:
            os.replace(part, dest)
            return None
        os.remove(part)                                            # a file that is not the pinned one is never kept
        return f"the download is not the pinned file ({why}); deleted"
    return f"could not finish the download ({last}); the part is kept for a resume"


def member_digests(zip_path):
    """-> {name: (size, sha256)} of every FILE in the zip, each member hashed while it streams out (the names are the zip's, with '/')"""
    out = {}
    with zipfile.ZipFile(zip_path) as z:
        for info in z.infolist():
            if info.is_dir():
                continue
            h = hashlib.sha256()
            with z.open(info) as fh:
                for block in iter(lambda: fh.read(CHUNK), b""):
                    h.update(block)
            out[info.filename] = (info.file_size, h.hexdigest())
    return out


def verify_unpacked(zip_path, folder):
    """the folder holds EXACTLY the files of the (already verified) zip, byte for byte -> (ok, why not).  A file that differs, a file that is missing and a file that is not in the zip (an extra
    program or DLL that would be run) are all failures: the zip's hash alone says nothing about what sits beside it on disk.  About half a second for the llama.cpp build."""
    if not os.path.isdir(folder):
        return False, "not unpacked"
    want = member_digests(zip_path)
    have = {}
    for root, _, files in os.walk(folder):
        for fn in files:
            path = os.path.join(root, fn)
            have[os.path.relpath(path, folder).replace(os.sep, "/")] = path
    missing, extra = sorted(set(want) - set(have)), sorted(set(have) - set(want))
    if missing or extra:
        return False, f"missing {missing[:3]}, not in the zip {extra[:3]}"
    for name, (size, digest) in want.items():
        if os.path.getsize(have[name]) != size or sha256_file(have[name]) != digest:
            return False, f"{name} is not what the zip holds"
    return True, ""


def unpack(zip_path, dest):
    """unpack a verified zip into a NEW folder, atomically: into dest + '.part' first, compared with the zip byte for byte, and only then renamed to dest - a failure of any kind leaves nothing at
    dest (a half-unpacked folder must never count as 'unpacked').  A name that is absolute, holds '..' or a drive is refused before anything is written -> None, or why not"""
    if os.path.exists(dest):
        return f"{dest} exists already"
    part = dest + ".part"
    shutil.rmtree(part, ignore_errors=True)
    try:
        with zipfile.ZipFile(zip_path) as z:
            bad = [n for n in z.namelist() if n.startswith(("/", "\\")) or ".." in n.replace("\\", "/").split("/") or ":" in n]
            if bad:
                return f"refusing to unpack: unsafe names {bad[:3]}"
            z.extractall(part)
        ok, why = verify_unpacked(zip_path, part)
        if not ok:
            return f"the unpacked files are not the zip's ({why})"
        os.replace(part, dest)
        return None
    except (OSError, zipfile.BadZipFile) as e:
        return f"could not unpack ({e})"
    finally:
        shutil.rmtree(part, ignore_errors=True)


def cmd_status(lock, root=HERE):
    for eid, (kind, e) in entries(lock).items():
        path = os.path.join(folder(kind, e, root), e["file"])
        ok, why = check_file(path, e)
        extra = ""
        if kind == "runtime":
            target = os.path.join(folder(kind, e, root), e["unpack_to"])
            if not os.path.isdir(target):
                extra = "; not unpacked"
            elif ok:
                good, bad = verify_unpacked(os.path.join(folder(kind, e, root), e["file"]), target)
                extra = "; unpacked, every file equals the zip's" if good else f"; UNPACKED FOLDER IS WRONG ({bad})"
        print(f"{eid:16s} {e['bytes'] / 2**20:9,.1f} MiB  {'OK (size and sha256 equal the lock)' if ok else 'missing' if why == 'not there' else 'WRONG: ' + why}{extra if ok else ''}   [{e['license']}]")
    return 0


def cmd_get(lock, ids, root=HERE, allow_local=False):
    known = entries(lock)
    unknown = [i for i in ids if i not in known]
    if not ids or unknown:
        print("STOPPED - name what to download, exactly: " + ", ".join(known) + (f"   (unknown: {unknown})" if unknown else ""))
        return 2
    status = 0
    for eid in ids:
        kind, e = known[eid]
        dest = os.path.join(folder(kind, e, root), e["file"])
        ok, why = check_file(dest, e)
        if ok:
            print(f"{eid}: already there and checked")
        elif os.path.exists(dest):
            print(f"{eid}: {dest} exists but is WRONG ({why}); it is not overwritten - move it away first")
            status = 1
            continue
        else:
            print(f"{eid}: downloading {e['bytes'] / 2**20:,.0f} MiB from {urllib.parse.urlparse(e['url']).hostname} ...")
            problem = download(e, dest, allow_local)
            if problem:
                print(f"{eid}: FAILED - {problem}")
                status = 1
                continue
            print(f"{eid}: downloaded, size and sha256 equal the lock")
        if kind == "runtime":
            target = os.path.join(folder(kind, e, root), e["unpack_to"])
            if os.path.isdir(target):
                good, bad = verify_unpacked(dest, target)
                if good:
                    print(f"{eid}: already unpacked, every file equals the zip's")
                else:
                    print(f"{eid}: the unpacked folder {target} is WRONG ({bad}); it is not touched - move it away and run get again")
                    status = 1
            else:
                problem = unpack(dest, target)
                if problem:
                    print(f"{eid}: FAILED - {problem}")
                    shutil.rmtree(target, ignore_errors=True)
                    status = 1
                else:
                    print(f"{eid}: unpacked into {target}")
    return status


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("status")
    g = sub.add_parser("get")
    g.add_argument("ids", nargs="*", help="the ids to download (see status); none = nothing is downloaded")
    a = ap.parse_args(argv)
    lock = load_lock()
    return cmd_status(lock) if a.cmd == "status" else cmd_get(lock, a.ids)


if __name__ == "__main__":
    sys.exit(main())
