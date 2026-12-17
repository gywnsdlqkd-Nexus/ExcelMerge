# -*- coding: utf-8 -*-
"""Build the ExcelMerge native module and install it into the package.

Run with the repo venv (no maturin, no PATH change, nothing installed):

    .venv/Scripts/python.exe -X utf8 native/build_native.py [--debug] [--test-hooks]

--test-hooks builds the `test` variant (cargo feature test-hooks: fault hook and the
test-only functions). The release guard in ExcelMerge.spec refuses that variant.

Steps (design memo v4 sections 1.2-1.4; reviews R1-09, R1-10, R2-06, R2-09, V1-04, V1-07):
  1. identity inputs: source hash, Cargo.lock hash, `rustc -vV` hash, interpreter
     version and EXT_SUFFIX; child environment only (PYO3_PYTHON,
     PYO3_BUILD_EXTENSION_MODULE=1, PYO3_USE_RAW_DYLIB=0, the identity variables)
  2. cargo build --locked --target x86_64-pc-windows-gnu [--release] [--features test-hooks],
     run from native/; the exact cdylib path comes from cargo's JSON compiler-artifact message
  3. stage the artifact as native/target/stage/excelmerge/_native<EXT_SUFFIX>
  4. validate the STAGED file: PE x64, imports python3XY.dll, exports PyInit__native,
     pyi-bindepend DLL closure, fresh-subprocess import, build_identity() equal to the
     expected inputs and variant
  5. only then replace excelmerge/_native<EXT_SUFFIX> and remove any other _native*.pyd
     there (build outputs of this script); a rejected artifact never replaces a working one

LINKING: pyo3 0.30 links python3XY.dll with `raw-dylib` by default. On this GNU
toolchain rustc then runs dlltool, which needs an assembler (`as`) that the
self-contained MinGW does not ship (measured in B1: "dlltool.exe: CreateProcess").
PYO3_USE_RAW_DYLIB=0 is pyo3's documented opt-out: GNU ld links the interpreter's MSVC
import library <base>/libs/python3XY.lib. If that link fails there is no approved
fallback (generate-import-lib is inert in pyo3 0.30): stop and report.

Exit code 0 only when every step passed. verify_installed() and check_collected() are
used by the release guard in ExcelMerge.spec (EXCELMERGE_REQUIRE_NATIVE=1).
"""
import argparse
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import uuid

NATIVE_DIR = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(NATIVE_DIR)
VENV_PY = os.path.join(REPO, ".venv", "Scripts", "python.exe")
CARGO = os.path.join(os.path.expanduser("~"), ".cargo", "bin", "cargo.exe")
RUSTC = os.path.join(os.path.dirname(CARGO), "rustc.exe")
TARGET = "x86_64-pc-windows-gnu"
LINK_MODE = "import-lib"            # PYO3_USE_RAW_DYLIB=0, see LINKING above
KNOWN_API_LEVELS = (1,)
# V2-01: the one effective-rustflags policy, shared by the cargo invocation and the guard.
# The builder passes exactly these flags through CARGO_ENCODED_RUSTFLAGS, which cargo
# applies instead of RUSTFLAGS and of every config-file rustflags (build.rustflags,
# target.<triple>.rustflags), so a project or user .cargo/config.toml cannot change them.
# build.rs embeds their id; expected_identity() requires the same id. Empty = no flags
# (memo 1.3: the default target needed no static-link flags).
EFFECTIVE_RUSTFLAGS = ()

# MinGW runtime DLLs that must never be needed by the .pyd (section 1.3).
DENY = {"libgcc_s_seh-1.dll", "libwinpthread-1.dll", "libstdc++-6.dll"}
# Windows system DLLs that are always acceptable.
ALLOW = {"kernel32.dll", "ntdll.dll", "msvcrt.dll", "advapi32.dll",
         "ws2_32.dll", "userenv.dll"}
ALLOW_PREFIX = ("api-ms-win-", "bcrypt")
# Inputs whose change must change the source hash (R1-10).
HASH_FILES = ("Cargo.toml", "Cargo.lock", "build.rs", os.path.join(".cargo", "config.toml"))


def _norm_bytes(path):
    with open(path, "rb") as f:
        return f.read().replace(b"\r\n", b"\n")


def source_hash(native_dir=NATIVE_DIR) -> str:
    """Hash of Cargo.toml, Cargo.lock, build.rs, .cargo/config.toml and src/**.

    CRLF is normalised to LF. The shim (stale check), the tests and the release guard
    recompute it.
    """
    files = [os.path.join(native_dir, n) for n in HASH_FILES]
    for root, _dirs, names in os.walk(os.path.join(native_dir, "src")):
        files += [os.path.join(root, n) for n in names]
    h = hashlib.sha256()
    for p in sorted(files, key=lambda p: os.path.relpath(p, native_dir).replace(os.sep, "/")):
        if not os.path.isfile(p):
            continue
        rel = os.path.relpath(p, native_dir).replace(os.sep, "/")
        h.update(rel.encode("utf-8") + b"\0" + _norm_bytes(p) + b"\0")
    return h.hexdigest()[:12]


def lock_hash(native_dir=NATIVE_DIR) -> str:
    return hashlib.sha256(_norm_bytes(os.path.join(native_dir, "Cargo.lock"))).hexdigest()[:12]


def rustc_hash() -> str:
    out = subprocess.run([RUSTC, "-vV"], capture_output=True, text=True)
    if out.returncode != 0:
        return "unknown"
    return hashlib.sha256(out.stdout.replace("\r\n", "\n").encode("utf-8")).hexdigest()[:12]


def file_sha256(path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def _py_info(py):
    """(EXT_SUFFIX, 'python3XY.dll', 'X.Y') of interpreter py."""
    out = subprocess.run([py, "-I", "-c",
                          "import sys, importlib.machinery as m; "
                          "print(m.EXTENSION_SUFFIXES[0]); "
                          "print('python%d%d.dll' % sys.version_info[:2]); "
                          "print('%d.%d' % sys.version_info[:2])"],
                         capture_output=True, text=True, check=True)
    ext, dll, ver = out.stdout.split()
    return ext.strip(), dll.strip().lower(), ver.strip()


def expected_pyd(py, repo=REPO):
    return os.path.join(repo, "excelmerge", "_native" + _py_info(py)[0])


def _fnv1a(data: bytes) -> int:
    """Same hash as build.rs fnv1a (64-bit FNV-1a)."""
    h = 0xcbf29ce484222325
    for b in data:
        h ^= b
        h = (h * 0x100000001b3) & 0xFFFFFFFFFFFFFFFF
    return h


def encoded_rustflags(flags=EFFECTIVE_RUSTFLAGS) -> str:
    """The CARGO_ENCODED_RUSTFLAGS value for a flag list (0x1f-separated)."""
    return "\x1f".join(flags)


def rustflags_id(flags=EFFECTIVE_RUSTFLAGS) -> str:
    """The rustflags field build.rs embeds for these flags ('-' when there are none)."""
    enc = encoded_rustflags(flags)
    return "-" if not enc else "%016x" % _fnv1a(enc.encode("utf-8"))


def locked_version(name, native_dir=NATIVE_DIR) -> str:
    """Version of package `name` in native/Cargo.lock ('unknown' if absent or not unique);
    the same rule as build.rs locked_version (read memo 4.3, calamine_version)."""
    want = 'name = "%s"' % name
    found = []
    with open(os.path.join(native_dir, "Cargo.lock"), "r", encoding="utf-8") as f:
        lines = f.read().splitlines()
    for i, line in enumerate(lines):
        if line.strip() == want and i + 1 < len(lines):
            nxt = lines[i + 1].strip()
            if nxt.startswith('version = "'):
                found.append(nxt[len('version = "'):].rstrip('"'))
    return found[0] if len(found) == 1 else "unknown"


def crate_version(native_dir=NATIVE_DIR) -> str:
    """[package] version of native/Cargo.toml (the guard compares it, V2-01)."""
    import tomllib
    with open(os.path.join(native_dir, "Cargo.toml"), "rb") as f:
        return tomllib.load(f)["package"]["version"]


def cargo_env(py, base=None):
    """Child environment of the cargo build: identity inputs plus the rustflags policy."""
    ext, _dll, ver = _py_info(py)
    env = dict(os.environ if base is None else base)
    env.pop("RUSTFLAGS", None)
    env.update({
        "PYO3_PYTHON": py,
        "PYO3_BUILD_EXTENSION_MODULE": "1",
        "PYO3_USE_RAW_DYLIB": "0",
        "CARGO_ENCODED_RUSTFLAGS": encoded_rustflags(),
        "EXCELMERGE_NATIVE_SRC_HASH": source_hash(),
        "EXCELMERGE_NATIVE_LOCK_HASH": lock_hash(),
        "EXCELMERGE_NATIVE_RUSTC_HASH": rustc_hash(),
        "EXCELMERGE_NATIVE_PY_VERSION": ver,
        "EXCELMERGE_NATIVE_EXT_SUFFIX": ext,
    })
    return env


def expected_identity(py, native_dir=NATIVE_DIR, variant="release"):
    """The identity fields a build from these sources for interpreter py must carry."""
    ext, _dll, ver = _py_info(py)
    exp = {
        "crate_version": crate_version(native_dir),
        "source_hash": source_hash(native_dir),
        "lock_hash": lock_hash(native_dir),
        "rustc_hash": rustc_hash(),
        "python_version": ver,
        "ext_suffix": ext,
        "target": TARGET,
        "variant": variant,
        "profile": "debug" if variant == "debug" else "release",
        "features": "test-hooks" if variant == "test" else "-",
        "link_mode": LINK_MODE,
        # V2-01: always compared, whatever .cargo/config.toml says (the builder overrides it)
        "rustflags": rustflags_id(),
        # read memo 4.3: the calamine engine version the shim pairs with the binding
        "calamine_version": locked_version("calamine", native_dir),
    }
    return exp


def identity_mismatches(ident, expected):
    """List of 'key: got != want' strings; also checks the API level."""
    bad = ["%s: %r != %r" % (k, ident.get(k), v) for k, v in expected.items() if ident.get(k) != v]
    if ident.get("api_level") not in KNOWN_API_LEVELS:
        bad.append("api_level: %r not in %r" % (ident.get("api_level"), KNOWN_API_LEVELS))
    return bad


def parse_identity(identity):
    """Readable version string '0.1.0+<hash>;variant=...;k=v' -> dict (diagnostics only)."""
    head, *pairs = identity.split(";")
    ver, _sep, h = head.partition("+")
    out = {"version": ver, "source_hash": h}
    for p in pairs:
        k, _s, v = p.partition("=")
        out[k] = v
    return out


def pe_check(path, py_dll):
    """PE facts with pefile (ships with PyInstaller): (ok, facts dict)."""
    import pefile
    pe = pefile.PE(path)
    try:
        machine = pe.FILE_HEADER.Machine
        imports = [e.dll.decode("ascii", "replace").lower()
                   for e in getattr(pe, "DIRECTORY_ENTRY_IMPORT", [])]
        exports = [s.name.decode("ascii", "replace")
                   for s in getattr(getattr(pe, "DIRECTORY_ENTRY_EXPORT", None), "symbols", []) or []
                   if s.name]
    finally:
        pe.close()
    facts = {"machine": hex(machine), "x64": machine == 0x8664, "imports": imports,
             "imports_python_dll": py_dll in imports,
             "exports_PyInit__native": "PyInit__native" in exports}
    ok = facts["x64"] and facts["imports_python_dll"] and facts["exports_PyInit__native"]
    return ok, facts


def check_dependencies(pyd, py_dll, repo=REPO):
    """Run pyi-bindepend on the .pyd. Returns (ok, raw_output, dll_list, bad_list)."""
    tool = os.path.join(repo, ".venv", "Scripts", "pyi-bindepend.exe")
    if not os.path.isfile(tool):
        tool = os.path.join(REPO, ".venv", "Scripts", "pyi-bindepend.exe")
    out = subprocess.run([tool, pyd], capture_output=True, text=True)
    raw = (out.stdout or "") + (out.stderr or "")
    if out.returncode != 0:
        return False, raw, [], ["pyi-bindepend exit %d" % out.returncode]
    pyd_base = os.path.basename(pyd).lower()
    dlls = []
    for tok in re.findall(r"[A-Za-z0-9_.+\-]+\.dll", raw, flags=re.I):
        name = tok.lower()
        if name != pyd_base and name not in dlls:
            dlls.append(name)
    sys32 = os.path.join(os.environ.get("SystemRoot", r"C:\Windows"), "System32")
    bad = []
    for name in dlls:
        if name in DENY:
            bad.append(name)
        elif name == py_dll or name in ALLOW or name.startswith(ALLOW_PREFIX):
            continue
        elif not os.path.isfile(os.path.join(sys32, name)):
            bad.append(name)
    return not bad, raw, dlls, bad


_PROBE = (
    "import json, sys; sys.path.insert(0, sys.argv[1]); import excelmerge._native as m; "
    "f = getattr(m, 'build_identity', None); "
    "print(json.dumps({'file': m.__file__, 'version': m.version(), "
    "'identity': dict(f()) if callable(f) else None}))")


def probe_identity(py, pkg_parent):
    """Import excelmerge._native from pkg_parent in a fresh interpreter.

    Returns (ok, dict or error text). The probe runs with cwd=pkg_parent and -I so no
    other copy of the package can be imported.
    """
    out = subprocess.run([py, "-X", "utf8", "-I", "-c", _PROBE, pkg_parent],
                         capture_output=True, text=True, cwd=pkg_parent)
    if out.returncode != 0:
        return False, (out.stdout + out.stderr).strip()
    res = json.loads(out.stdout.strip().splitlines()[-1])
    want_dir = os.path.normcase(os.path.join(os.path.abspath(pkg_parent), "excelmerge"))
    if os.path.normcase(os.path.dirname(os.path.abspath(res["file"]))) != want_dir:
        return False, "imported the wrong file: %s" % res["file"]
    if res["identity"] is None:
        return False, "module has no build_identity()"
    return True, res


def validate(pyd, py, pkg_parent, native_dir, variant):
    """All checks of one .pyd that sits at <pkg_parent>/excelmerge/. (ok, message, facts)."""
    _ext, py_dll, _ver = _py_info(py)
    ok_pe, pe = pe_check(pyd, py_dll)
    if not ok_pe:
        return False, "PE check failed: %s" % json.dumps(pe), {"pe": pe}
    ok_dep, raw, dlls, bad = check_dependencies(pyd, py_dll)
    facts = {"pe": pe, "bindepend": raw.strip(), "dlls": dlls}
    if not ok_dep:
        return False, "disallowed DLL dependencies: %s" % ", ".join(bad), facts
    ok, res = probe_identity(py, pkg_parent)
    if not ok:
        return False, "fresh import failed: %s" % res, facts
    facts.update(res)
    bad = identity_mismatches(res["identity"], expected_identity(py, native_dir, variant))
    if bad:
        return False, "identity does not match the expected %s build: %s" % (variant, "; ".join(bad)), facts
    return True, "ok", facts


def verify_installed(py=None, repo=REPO):
    """Release check of the installed module.

    Exactly one excelmerge/_native<EXT_SUFFIX> and no other _native*.pyd; PE and DLL
    closure; fresh import; build_identity() equal to the current inputs with
    variant=release. Returns (ok, message, info) where info has 'dest' (package-relative,
    forward slashes) and 'sha256' of the verified file, for check_collected().
    """
    py = py or sys.executable
    dest = expected_pyd(py, repo)
    pkg = os.path.join(repo, "excelmerge")
    found = sorted(n for n in os.listdir(pkg) if n.lower().startswith("_native") and n.lower().endswith(".pyd"))
    if not os.path.isfile(dest):
        return False, "expected %s, found %r" % (os.path.basename(dest), found), {}
    if found != [os.path.basename(dest)]:
        return False, "unexpected native files next to it: %r" % found, {}
    sha = file_sha256(dest)
    ok, msg, facts = validate(dest, py, repo, os.path.join(repo, "native"), "release")
    if not ok:
        return False, msg, {}
    info = {"dest": "excelmerge/" + os.path.basename(dest), "sha256": sha,
            "identity": facts["identity"]}
    return True, "native %s ok (%s sha256 %s)" % (facts["version"], os.path.basename(dest), sha), info


def check_collected(toc, expected_dest, expected_sha):
    """Post-Analysis check: the extension is collected exactly once, at the expected
    destination, and the collected source file has the verified SHA-256.

    toc: PyInstaller TOC entries (dest_name, src_name, typecode). Any entry whose
    destination or source basename looks like _native*.pyd counts.
    """
    def is_native(name):
        b = os.path.basename(str(name).replace("\\", "/")).lower()
        return b.startswith("_native") and b.endswith(".pyd")

    hits = [e for e in toc if is_native(e[0]) or is_native(e[1])]
    if len(hits) != 1:
        return False, "expected exactly one collected native extension, got %d: %r" % (
            len(hits), [e[0] for e in hits])
    dest, src = str(hits[0][0]).replace("\\", "/"), hits[0][1]
    if dest.lower() != expected_dest.lower():
        return False, "collected at %s, expected %s" % (dest, expected_dest)
    if not os.path.isfile(src):
        return False, "collected source missing: %s" % src
    got = file_sha256(src)
    if got != expected_sha:
        return False, "collected file sha256 %s != verified %s" % (got, expected_sha)
    return True, "collected once at %s, sha256 %s" % (dest, got)


def check_native_directory(contents, expected_dest, expected_sha):
    """완성된 onedir의 실제 확장 파일을 빌드 검증 시점의 해시와 비교한다."""
    path = os.path.join(contents, expected_dest)
    if not os.path.isfile(path):
        return False, "missing final native extension: %s" % path
    got = file_sha256(path)
    return got == expected_sha, "final native sha256 %s (expected %s)" % (got, expected_sha)


def read_pairing_table(repo):
    """READ_PAIRING of excelmerge/native.py (read memo v2 4.3), read with ast (no import):
    {binding sha256: (binding label, calamine version)}."""
    import ast
    with open(os.path.join(repo, "excelmerge", "native.py"), encoding="utf-8") as f:
        tree = ast.parse(f.read())
    for node in tree.body:
        if isinstance(node, ast.Assign) and any(getattr(t, "id", None) == "READ_PAIRING" for t in node.targets):
            return ast.literal_eval(node.value)
    raise ValueError("READ_PAIRING not found in excelmerge/native.py")


def check_binding_collected(toc, table):
    """Post-Analysis check (read memo v2 12.6): the python-calamine binding extension is
    collected exactly once and its SHA-256 is a key of the read pairing table, so the
    frozen app's native reads pass the run-time pairing check (native.check_read_pairing)
    instead of falling back as incompatible.

    toc: PyInstaller TOC entries (dest_name, src_name, typecode). Any entry whose
    destination or source basename looks like _python_calamine*.pyd counts.
    """
    def is_binding(name):
        b = os.path.basename(str(name).replace("\\", "/")).lower()
        return b.startswith("_python_calamine") and b.endswith(".pyd")

    hits = [e for e in toc if is_binding(e[0]) or is_binding(e[1])]
    if len(hits) != 1:
        return False, "expected exactly one collected python-calamine binding, got %d: %r" % (
            len(hits), [e[0] for e in hits])
    dest, src = str(hits[0][0]).replace("\\", "/"), hits[0][1]
    if hits[0][2] != "EXTENSION":
        return False, "expected EXTENSION for binding at %s" % dest
    from importlib.machinery import EXTENSION_SUFFIXES
    if dest.lower() not in {"python_calamine/_python_calamine" + suffix.lower() for suffix in EXTENSION_SUFFIXES}:
        return False, "binding destination is not importable: %s" % dest
    if not os.path.isfile(src):
        return False, "collected binding source missing: %s" % src
    got = file_sha256(src)
    pair = table.get(got)
    if pair is None:
        return False, "collected python-calamine binding %s sha256 %s is not in READ_PAIRING" % (dest, got)
    return True, "python-calamine binding collected once at %s, sha256 %s = %s / calamine %s" % (
        dest, got, pair[0], pair[1])


def install(artifact, py, repo, variant, native_dir=None, stage_root=None):
    """Stage, validate, then replace. Returns (rc, message). rc 0 = installed.

    A staged artifact that fails validation never replaces the existing extension.
    After a successful replace, any other _native*.pyd in the package (an older ABI tag,
    a build output of this script) is removed; if that fails the build fails.
    """
    native_dir = native_dir or os.path.join(repo, "native")
    ext = _py_info(py)[0]
    own_stage = stage_root is None
    if own_stage:
        # V2-03: a private stage per invocation, so overlapping builds (release and
        # test-hooks) never validate or publish each other's payload.
        os.makedirs(os.path.join(native_dir, "target"), exist_ok=True)
        stage_root = tempfile.mkdtemp(prefix="stage-", dir=os.path.join(native_dir, "target"))
    else:
        shutil.rmtree(stage_root, ignore_errors=True)
    try:
        return _install_staged(artifact, py, repo, variant, native_dir, ext, stage_root)
    finally:
        if own_stage:
            shutil.rmtree(stage_root, ignore_errors=True)


class _InstallLock:
    """Serializes the final replacement, old-tag cleanup and publication check for one
    package (V2-03): an exclusively created lock file under native/target."""

    def __init__(self, native_dir, timeout=120.0):
        self.path = os.path.join(native_dir, "target", "install.lock")
        self.timeout = timeout

    def __enter__(self):
        os.makedirs(os.path.dirname(self.path), exist_ok=True)
        end = time.monotonic() + self.timeout
        while True:
            try:
                fd = os.open(self.path, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
                os.write(fd, str(os.getpid()).encode())
                os.close(fd)
                return self
            except FileExistsError:
                if time.monotonic() > end:
                    raise TimeoutError("another install holds %s (delete it if no build runs)"
                                       % self.path)
                time.sleep(0.05)

    def __exit__(self, *exc):
        try:
            os.remove(self.path)
        except OSError:
            pass
        return False


def _install_staged(artifact, py, repo, variant, native_dir, ext, stage_root):
    stage_pkg = os.path.join(stage_root, "excelmerge")
    os.makedirs(stage_pkg)
    shutil.copyfile(os.path.join(repo, "excelmerge", "__init__.py"), os.path.join(stage_pkg, "__init__.py"))
    staged = os.path.join(stage_pkg, "_native" + ext)
    shutil.copyfile(artifact, staged)
    ok, msg, facts = validate(staged, py, stage_root, native_dir, variant)
    print("[4/5] staged %s" % staged)
    if facts.get("pe"):
        print("      PE: %s" % json.dumps(facts["pe"]))
    if facts.get("bindepend"):
        print("      pyi-bindepend:\n%s" % facts["bindepend"])
    if not ok:
        return 5, "[FAIL] staged artifact rejected, installed extension left unchanged: %s" % msg
    print("      identity: %s" % json.dumps(facts["identity"], sort_keys=True))
    staged_sha = file_sha256(staged)
    pkg = os.path.join(repo, "excelmerge")
    dest = os.path.join(pkg, "_native" + ext)
    with _InstallLock(native_dir):
        # private publish temp file (V2-03), then the published bytes must be the staged ones
        tmp = "%s.tmp-%d-%s" % (dest, os.getpid(), uuid.uuid4().hex[:8])
        shutil.copyfile(staged, tmp)
        try:
            os.replace(tmp, dest)
        except OSError as e:
            os.remove(tmp)
            return 4, "[FAIL] cannot replace %s (is it loaded by a running process?): %s" % (dest, e)
        if file_sha256(dest) != staged_sha:
            return 9, "[FAIL] published %s does not have the validated bytes" % dest
        for n in sorted(os.listdir(pkg)):
            p = os.path.join(pkg, n)
            if (n.lower().startswith("_native") and n.lower().endswith(".pyd")
                    and os.path.normcase(p) != os.path.normcase(dest)):
                try:
                    os.remove(p)
                    print("      removed other native build output: %s" % n)
                except OSError as e:
                    return 8, "[FAIL] cannot remove other native file %s: %s" % (p, e)
        size = os.path.getsize(dest)
    return 0, "[5/5] %s  %d bytes  sha256 %s  version=%s" % (dest, size, staged_sha, facts["version"])


def _cargo_build(debug, test_hooks, env):
    cmd = [CARGO, "build", "--locked", "--target", TARGET, "--message-format=json-render-diagnostics"]
    if not debug:
        cmd.append("--release")
    if test_hooks:
        cmd += ["--features", "test-hooks"]
    print("[2/5] (cwd native/) %s" % " ".join(cmd), flush=True)
    # stdout carries the JSON messages; stderr (progress and diagnostics) streams through.
    proc = subprocess.run(cmd, cwd=NATIVE_DIR, env=env, stdout=subprocess.PIPE, text=True)
    artifacts = []
    for line in proc.stdout.splitlines():
        try:
            msg = json.loads(line)
        except ValueError:
            continue
        tgt = msg.get("target") or {}
        if (msg.get("reason") == "compiler-artifact" and tgt.get("name") == "_native"
                and "cdylib" in tgt.get("kind", [])):
            artifacts += [f for f in msg.get("filenames", []) if f.lower().endswith(".dll")]
    return proc.returncode, artifacts


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--debug", action="store_true", help="debug profile instead of release")
    ap.add_argument("--test-hooks", action="store_true", help="build the test variant")
    args = ap.parse_args(argv)
    variant = "test" if args.test_hooks else ("debug" if args.debug else "release")

    py = VENV_PY if os.path.isfile(VENV_PY) else sys.executable
    if not os.path.isfile(CARGO):
        print("[FAIL] cargo not found: %s" % CARGO)
        return 2
    ext, _dll, ver = _py_info(py)
    env = cargo_env(py)
    print("[1/5] variant=%s PYO3_PYTHON=%s PYO3_BUILD_EXTENSION_MODULE=1 PYO3_USE_RAW_DYLIB=0 "
          "source=%s lock=%s rustc=%s python=%s ext=%s" % (
              variant, py, env["EXCELMERGE_NATIVE_SRC_HASH"], env["EXCELMERGE_NATIVE_LOCK_HASH"],
              env["EXCELMERGE_NATIVE_RUSTC_HASH"], ver, ext))
    rc, artifacts = _cargo_build(args.debug, args.test_hooks, env)
    if rc != 0:
        print("[FAIL] cargo build exit %d" % rc)
        return rc
    if len(artifacts) != 1:
        print("[FAIL] expected exactly one cdylib artifact, got %r" % artifacts)
        return 3
    print("[3/5] artifact %s" % artifacts[0])
    rc, msg = install(artifacts[0], py, REPO, variant)
    print(msg)
    if rc == 0:
        print("[OK] native module built (%s variant)" % variant)
    return rc


if __name__ == "__main__":
    sys.exit(main())
