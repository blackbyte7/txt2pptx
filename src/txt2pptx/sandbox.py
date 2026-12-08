"""Static validation and isolated execution of LLM-generated python-pptx code.

The experimental code-generation mode is disabled by default (``TXT2PPTX_ENABLE_CODE_EXECUTION``). When it
is enabled, generated code passes two independent layers:

1. **Static** - an AST allow-list: only a few imports, no private/dunder attributes, no attributes that lead
   to dangerous modules (``typing.sys``, ``pptx.api.os`` ...), no introspection builtins.
2. **Runtime** - a separate interpreter (``python -I``) in an empty temporary directory with a minimal
   environment (no credentials), a hard timeout, OS resource limits where available, and a
   :pep:`578` audit hook installed *before* the generated code runs. The hook (which cannot be removed)
   blocks process creation, networking, native code loading, environment changes, and any file access
   outside the work directory (reads are additionally allowed inside the Python installation).

This is strong defence in depth, but still not a VM: run the service in a container when enabling it.
"""

from __future__ import annotations

import ast
import os
import subprocess
import sys
import tempfile
from dataclasses import dataclass
from pathlib import Path

ALLOWED_IMPORTS = frozenset({"pptx", "math", "datetime", "json", "typing", "collections", "enum"})
FORBIDDEN_NAMES = frozenset(
    {
        "eval",
        "exec",
        "compile",
        "open",
        "input",
        "breakpoint",
        "help",
        "exit",
        "quit",
        "globals",
        "locals",
        "vars",
        "dir",
        "getattr",
        "setattr",
        "delattr",
        "hasattr",
        "memoryview",
        "classmethod",
        "staticmethod",
        "super",
        "type",
        "object",
        "property",
    }
)
FORBIDDEN_ATTRIBUTES = frozenset(
    {
        # file access / persistence
        "save", "add_picture", "add_movie", "add_ole_object", "open", "read", "write", "load", "system",
        # attributes through which allowed modules expose dangerous ones (e.g. typing.sys, pptx.api.os)
        "os", "sys", "io", "subprocess", "shutil", "socket", "importlib", "ctypes", "pathlib", "tempfile",
        "zipfile", "builtins", "modules", "codecs", "pickle", "marshal", "gc", "inspect", "threading",
        "signal", "platform", "sysconfig", "site", "runpy", "warnings", "weakref", "xlsxwriter", "lxml",
        "etree", "PIL", "Image",
        # frame / code object introspection
        "f_globals", "f_locals", "f_builtins", "f_back", "f_code", "gi_frame", "gi_code", "cr_frame",
        "cr_code", "ag_frame", "tb_frame", "tb_next",
    }
)  # fmt: skip

_RUNNER = r"""
import os
import sys
import sysconfig

sys.dont_write_bytecode = True  # imports must never write .pyc files outside the work dir

# Import everything generated code may legitimately need *before* the guard is installed.
import collections, datetime, enum, json, math, typing  # noqa: E401
import pptx
from pptx.presentation import Presentation as _Presentation
import pptx.chart.data, pptx.chart.xlsx, pptx.dml.color, pptx.enum.chart, pptx.enum.dml  # noqa: E401
import pptx.enum.shapes, pptx.enum.text, pptx.util  # noqa: E401

WORK = os.path.normcase(os.path.realpath(os.getcwd()))
_read_roots = {sys.prefix, sys.base_prefix, sys.exec_prefix, sys.base_exec_prefix}
_read_roots.add(os.path.dirname(pptx.__file__))
for _name in ("stdlib", "platstdlib", "purelib", "platlib"):
    try:
        _read_roots.add(sysconfig.get_path(_name))
    except KeyError:
        pass
READ_ROOTS = tuple(os.path.normcase(os.path.realpath(p)) for p in _read_roots if p)

with open(sys.argv[1], encoding="utf-8") as fh:
    CODE = compile(fh.read(), "generated_deck.py", "exec")
TARGET = os.path.normcase(os.path.realpath(sys.argv[2]))

try:  # POSIX resource limits: memory, file size, no new processes
    import resource
    resource.setrlimit(resource.RLIMIT_AS, (2 << 30, 2 << 30))
    resource.setrlimit(resource.RLIMIT_FSIZE, (200 << 20, 200 << 20))
    resource.setrlimit(resource.RLIMIT_NPROC, (0, 0))
except Exception:
    pass

_BLOCKED_PREFIXES = (
    "subprocess.", "os.system", "os.exec", "os.posix_spawn", "os.spawn", "os.startfile", "os.fork",
    "os.kill", "os.putenv", "os.unsetenv", "os.chdir", "os.chroot", "pty.", "socket.", "ssl.", "urllib.",
    "http.", "ftplib.", "smtplib.", "poplib.", "imaplib.", "nntplib.", "telnetlib.", "webbrowser.",
    "ctypes.", "cffi.", "winreg.", "msvcrt.", "_winapi.", "sys.addaudithook", "sys.settrace",
    "sys.setprofile", "sys.remote_exec", "sys._getframe", "sys.monitoring", "code.__new__",
    "function.__new__", "object.__setattr__", "object.__delattr__", "mmap.", "resource.setrlimit",
)
_PATH_EVENTS = {
    "os.remove", "os.rename", "os.rmdir", "os.mkdir", "os.chmod", "os.chown", "os.link", "os.symlink",
    "os.truncate", "os.utime", "os.listdir", "os.scandir", "os.walk", "os.chflags", "os.lchflags",
    "os.setxattr", "os.removexattr", "os.listxattr", "os.getxattr", "shutil.copyfile", "shutil.copymode",
    "shutil.copystat", "shutil.copytree", "shutil.move", "shutil.rmtree", "shutil.chown",
    "shutil.make_archive", "shutil.unpack_archive", "glob.glob", "glob.glob/2", "pathlib.Path.glob",
    "pathlib.Path.rglob", "tempfile.mkstemp", "tempfile.mkdtemp",
}  # fmt: skip
_WRITE_FLAGS = os.O_WRONLY | os.O_RDWR | os.O_APPEND | os.O_CREAT | getattr(os, "O_TRUNC", 0)


def _inside(path, roots):
    try:
        real = os.path.normcase(os.path.realpath(os.fspath(path)))
    except (TypeError, ValueError):
        return False
    return any(real == r or real.startswith(r.rstrip(os.sep) + os.sep) for r in roots)


_BLOCKED_IMPORTS = {
    "ctypes", "_ctypes", "cffi", "subprocess", "_posixsubprocess", "multiprocessing", "_multiprocessing",
    "socket", "_socket", "ssl", "_ssl", "select", "selectors", "asyncio", "mmap", "winreg", "_winapi",
    "msvcrt", "pty", "fcntl", "resource", "signal", "_thread", "threading", "concurrent", "webbrowser",
    "urllib", "http", "ftplib", "smtplib", "importlib", "runpy", "code", "codeop", "pdb", "shutil",
}
VIOLATIONS = []


class SandboxViolation(RuntimeError):
    pass


def _deny(event, detail=""):
    message = f"blocked by sandbox: {event} {detail}".strip()
    VIOLATIONS.append(message)  # recorded even if the generated code swallows the exception
    raise SandboxViolation(message)


def _guard(event, args):
    if event.startswith(_BLOCKED_PREFIXES):
        _deny(event)
    if event == "import" and args and str(args[0]).split(".")[0] in _BLOCKED_IMPORTS:
        _deny(event, repr(args[0]))
    if event == "open":
        path, mode, flags = (list(args) + [None, None, None])[:3]
        if path is None or isinstance(path, int):
            return
        writing = isinstance(mode, str) and any(c in mode for c in "wax+")
        writing = writing or bool((flags or 0) & _WRITE_FLAGS)
        allowed = (WORK,) if writing else (WORK, *READ_ROOTS)
        if not _inside(path, allowed):
            _deny(event, repr(path))
    elif event in _PATH_EVENTS:
        paths = [a for a in args if isinstance(a, (str, bytes, os.PathLike))]
        if not paths and event in {"os.listdir", "os.scandir"}:
            return  # current directory == WORK
        for path in paths:
            if not _inside(path, (WORK,)):
                _deny(event, repr(path))


sys.addaudithook(_guard)

def _abort_on_violations():
    if VIOLATIONS:
        for message in VIOLATIONS:
            print(message, file=sys.stderr)
        sys.stderr.flush()
        os._exit(3)  # skip atexit/cleanup code the generated code may have registered


namespace = {"__name__": "__main__"}
try:
    exec(CODE, namespace)
finally:
    _abort_on_violations()
prs = namespace.get("prs")
if not isinstance(prs, _Presentation):
    prs = next((v for v in namespace.values() if isinstance(v, _Presentation)), None)
if prs is None:
    sys.exit("generated code did not create a Presentation (expected a variable named 'prs')")
prs.save(TARGET)
_abort_on_violations()  # e.g. triggered by a property evaluated during save
print(f"saved {len(prs.slides)} slides")
"""


class UnsafeCodeError(ValueError):
    """Generated code violates the static safety policy."""


@dataclass
class ExecutionResult:
    output_path: Path
    stdout: str
    stderr: str


def validate_code(code: str) -> list[str]:
    """Return a list of policy violations (empty when the code is acceptable)."""
    try:
        tree = ast.parse(code)
    except SyntaxError as exc:
        return [f"Syntax error: {exc}"]

    problems: list[str] = []
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            for alias in node.names:
                if alias.name.split(".")[0] not in ALLOWED_IMPORTS:
                    problems.append(f"import of '{alias.name}' is not allowed")
        elif isinstance(node, ast.ImportFrom):
            if node.level or not node.module or node.module.split(".")[0] not in ALLOWED_IMPORTS:
                problems.append(f"import from '{node.module or '.'}' is not allowed")
        elif isinstance(node, ast.Name):
            if node.id in FORBIDDEN_NAMES or node.id.startswith("__"):
                problems.append(f"use of '{node.id}' is not allowed")
        elif isinstance(node, ast.Attribute):
            if node.attr.startswith("_"):
                problems.append(f"access to private attribute '.{node.attr}' is not allowed")
            elif node.attr in FORBIDDEN_ATTRIBUTES:
                problems.append(f"call to '.{node.attr}' is not allowed")
        elif isinstance(node, ast.Global | ast.Nonlocal | ast.AsyncFunctionDef | ast.Await):
            problems.append(f"'{type(node).__name__}' statements are not allowed")
    return sorted(set(problems))


def strip_save_calls(code: str) -> str:
    """Remove ``<expr>.save(...)`` statements; the runner saves the deck itself."""
    tree = ast.parse(code)

    class _Stripper(ast.NodeTransformer):
        def visit_Expr(self, node: ast.Expr) -> ast.AST | None:
            call = node.value
            if (
                isinstance(call, ast.Call)
                and isinstance(call.func, ast.Attribute)
                and call.func.attr == "save"
            ):
                return None
            return node

    tree = _Stripper().visit(tree)
    # Re-fill blocks that became empty.
    for node in ast.walk(tree):
        for attr in ("body", "orelse", "finalbody"):
            block = getattr(node, attr, None)
            if isinstance(block, list) and not block and attr == "body":
                block.append(ast.Pass())
    return ast.unparse(ast.fix_missing_locations(tree))


def _minimal_env(work_dir: Path | None = None) -> dict[str, str]:
    """Only what the interpreter needs; no credentials. Temp files are redirected into *work_dir*."""
    keep = ("PATH", "SYSTEMROOT", "WINDIR", "LANG", "LC_ALL")
    env = {k: os.environ[k] for k in keep if k in os.environ}
    env["PYTHONIOENCODING"] = "utf-8"
    env["PYTHONDONTWRITEBYTECODE"] = "1"
    if work_dir is not None:
        env["TMPDIR"] = env["TEMP"] = env["TMP"] = str(work_dir)
    return env


def execute_presentation_code(code: str, output_path: Path, *, timeout: int = 60) -> ExecutionResult:
    """Validate *code*, run it in an isolated subprocess and save the resulting deck to *output_path*."""
    code = strip_save_calls(code) if "save" in code else code
    problems = validate_code(code)
    if problems:
        raise UnsafeCodeError("; ".join(problems))
    return _run_guarded(code, output_path, timeout=timeout)


def _run_guarded(code: str, output_path: Path, *, timeout: int) -> ExecutionResult:
    """Run *code* under the runtime guard only (no static validation; used directly by tests)."""
    with tempfile.TemporaryDirectory(prefix="txt2pptx-") as tmp:
        work = Path(tmp)
        (work / "generated_deck.py").write_text(code, encoding="utf-8")
        (work / "runner.py").write_text(_RUNNER, encoding="utf-8")
        target = work / "deck.pptx"
        try:
            proc = subprocess.run(
                [sys.executable, "-I", "-B", "runner.py", "generated_deck.py", "deck.pptx"],
                cwd=work,
                env=_minimal_env(work),
                capture_output=True,
                text=True,
                timeout=timeout,
                check=False,
            )
        except subprocess.TimeoutExpired as exc:
            raise RuntimeError(f"Generated code timed out after {timeout}s") from exc
        if proc.returncode != 0 or not target.exists():
            detail = (proc.stderr or proc.stdout).strip()[-2000:]
            blocked = [line for line in detail.splitlines() if line.startswith("blocked by sandbox")]
            if blocked:
                raise UnsafeCodeError("; ".join(dict.fromkeys(blocked)))
            raise RuntimeError(f"Generated code failed (exit {proc.returncode}): {detail}")
        output_path.parent.mkdir(parents=True, exist_ok=True)
        output_path.write_bytes(target.read_bytes())
        return ExecutionResult(output_path, proc.stdout, proc.stderr)
