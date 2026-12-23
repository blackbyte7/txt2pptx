"""Static validation and isolated execution of LLM-generated python-pptx code.

The experimental code-generation mode is disabled by default (``TXT2PPTX_ENABLE_CODE_EXECUTION``). When it
is enabled, generated code has to pass two independent layers:

1. **Static** - an allow-list of modules *and* of the names that may be used from them. Modules are only
   usable as ``module.name``, so generated code never holds a module object and cannot walk from an allowed
   module to the ones it imports (``typing.sys``, ``enum.bltns``, ``pptx.api.os`` ...). Private and dunder
   attributes, introspection builtins and everything that evaluates strings are rejected.
2. **Runtime** - a separate interpreter (``python -I``) in an empty temporary directory with a minimal
   environment (no credentials), a hard timeout, OS resource limits where available, and a :pep:`578` audit
   hook. Once the hook is active, no further code can be compiled, imported or executed from strings, and
   processes, network, native code and files outside the work directory are off limits (reading is also
   allowed inside the Python installation). The first violation ends the process immediately.

An in-process guard makes escapes hard but is **not a security boundary** like a container or VM. Run the
service in a container without secrets when enabling this mode.
"""

from __future__ import annotations

import ast
import importlib
import os
import subprocess
import sys
import tempfile
from dataclasses import dataclass
from pathlib import Path
from types import ModuleType

# Names that may be used from each standard library module (None = everything public).
_STDLIB_NAMES: dict[str, frozenset[str] | None] = {
    "math": None,
    "datetime": frozenset({"date", "datetime", "time", "timedelta", "timezone", "UTC"}),
    "json": frozenset({"dumps", "loads", "JSONDecodeError"}),
    "collections": frozenset({"ChainMap", "Counter", "OrderedDict", "defaultdict", "deque"}),
    "collections.abc": frozenset(
        {"Callable", "Collection", "Iterable", "Iterator", "Mapping", "MutableMapping", "Sequence", "Set"}
    ),
    "enum": frozenset({"Enum", "Flag", "IntEnum", "IntFlag", "StrEnum", "auto", "unique"}),
    "typing": frozenset(
        {
            "Any", "Callable", "ClassVar", "Dict", "Final", "FrozenSet", "Iterable", "Iterator", "List",
            "Literal", "Mapping", "NoReturn", "Optional", "Sequence", "Set", "Tuple", "Type", "TypeAlias",
            "TypeVar", "Union", "cast",
        }
    ),
}  # fmt: skip
# Parts of python-pptx needed to build slides. Within them, only classes and functions defined by python-pptx
# itself are usable, not the modules they import.
_PPTX_MODULES = (
    "pptx.chart", "pptx.dml", "pptx.enum", "pptx.shapes", "pptx.table", "pptx.text", "pptx.util",
)  # fmt: skip
ALLOWED_IMPORTS = frozenset({"pptx", *(name for name in _STDLIB_NAMES if "." not in name)})

FORBIDDEN_NAMES = frozenset(
    {
        "eval", "exec", "compile", "open", "input", "breakpoint", "help", "exit", "quit", "globals", "locals",
        "vars", "dir", "getattr", "setattr", "delattr", "hasattr", "memoryview", "classmethod",
        "staticmethod", "super", "type", "object", "property",
    }
)  # fmt: skip
# Second line of defence for attributes of arbitrary objects, whose type is not known statically.
FORBIDDEN_ATTRIBUTES = frozenset(
    {
        # evaluate or execute strings
        "eval", "exec", "compile", "get_type_hints", "ForwardRef", "evaluate", "evaluate_forward_ref",
        # file access / persistence
        "save", "add_picture", "add_movie", "add_ole_object", "open", "read", "write", "load", "system",
        # modules
        "os", "sys", "io", "subprocess", "shutil", "socket", "importlib", "ctypes", "pathlib", "tempfile",
        "zipfile", "builtins", "bltns", "modules", "codecs", "pickle", "marshal", "gc", "inspect",
        "threading", "signal", "platform", "sysconfig", "site", "runpy", "warnings", "weakref", "xlsxwriter",
        "lxml", "etree", "PIL", "Image",
        # frame / code object introspection
        "f_globals", "f_locals", "f_builtins", "f_back", "f_code", "gi_frame", "gi_code", "cr_frame",
        "cr_code", "ag_frame", "tb_frame", "tb_next",
    }
)  # fmt: skip

_RUNNER = r"""
import io
import linecache  # noqa: F401 - used by traceback
import os
import sys
import sysconfig
import tokenize  # noqa: F401 - used by linecache
import traceback

sys.dont_write_bytecode = True  # imports must never write .pyc files outside the work dir

import collections.abc, datetime, enum, json, math, typing  # noqa: E401
import importlib, pkgutil  # noqa: E401
import pptx
from pptx.presentation import Presentation as _Presentation

# Generated code cannot import anything from disk once the guard is active, so load all of it now.
for _module in pkgutil.walk_packages(pptx.__path__, "pptx."):
    importlib.import_module(_module.name)


def _warm_up():
    # Exercise what is loaded lazily (codecs, default templates, the workbook writer).
    from pptx.chart.data import CategoryChartData, XyChartData
    from pptx.enum.chart import XL_CHART_TYPE

    deck = pptx.Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[5])
    slide.shapes.title.text = "\u00e4"
    data = CategoryChartData()
    data.categories = [datetime.date(2026, 1, 1), datetime.date(2026, 2, 1)]
    data.add_series("s", (1, 2.5))
    slide.shapes.add_chart(XL_CHART_TYPE.LINE, 0, 0, 100, 100, data)
    xy = XyChartData()
    xy.add_series("s").add_data_point(1, 2)
    slide.shapes.add_chart(XL_CHART_TYPE.XY_SCATTER, 0, 0, 100, 100, xy)
    slide.shapes.add_table(1, 1, 0, 0, 100, 100).table.cell(0, 0).text = "x"
    slide.shapes.add_textbox(0, 0, 100, 100).text_frame.paragraphs[0].add_run().hyperlink.address = "http://x"
    slide.notes_slide.notes_text_frame.text = "n"
    deck.core_properties.title = "t"
    deck.save(io.BytesIO())
    try:
        raise ValueError
    except ValueError:
        traceback.format_exc()


_warm_up()

_roots = {sys.prefix, sys.base_prefix, sys.exec_prefix, sys.base_exec_prefix, os.path.dirname(pptx.__file__)}
_roots.update(sysconfig.get_path(name) for name in ("stdlib", "platstdlib", "purelib", "platlib"))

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


def _install_guard(code, read_roots):
    # Everything the hook uses is bound to local names. No module global refers to it or its state, so
    # generated code that got past the static checks has nothing to replace.
    write, exit_now, realpath, normcase = os.write, os._exit, os.path.realpath, os.path.normcase
    fspath, separator, PathLike = os.fspath, os.sep, os.PathLike
    any_, bool_, isinstance_, repr_, str_ = any, bool, isinstance, repr, str
    integer, text, path_types = int, str, (str, bytes, os.PathLike)
    errors = (TypeError, ValueError)
    write_flags = os.O_WRONLY | os.O_RDWR | os.O_APPEND | os.O_CREAT | getattr(os, "O_TRUNC", 0)
    work = (normcase(realpath(os.getcwd())),)
    readable = (*work, *(normcase(realpath(p)) for p in read_roots if p))
    allowed_code = [code]

    blocked_events = frozenset({
        "import", "compile", "marshal.loads", "marshal.load", "code.__new__", "function.__new__",
        "object.__setattr__", "object.__delattr__", "sys._getframe", "sys._current_frames",
        "sys._current_exceptions", "sys.addaudithook", "sys.settrace", "sys.setprofile", "sys.remote_exec",
        "pickle.find_class", "resource.setrlimit",
    })
    blocked_prefixes = (
        "subprocess.", "os.system", "os.exec", "os.posix_spawn", "os.spawn", "os.startfile", "os.fork",
        "os.kill", "os.putenv", "os.unsetenv", "os.chdir", "os.fchdir", "os.chroot", "pty.", "socket.",
        "ssl.", "urllib.", "http.", "ftplib.", "smtplib.", "poplib.", "imaplib.", "webbrowser.", "ctypes.",
        "cffi.", "winreg.", "msvcrt.", "_winapi.", "sys.monitoring", "mmap.", "gc.", "_thread.", "signal.",
        "faulthandler.", "syslog.", "fcntl.", "sqlite3.", "cpython.run_",
    )
    path_prefixes = ("shutil.", "glob.", "pathlib.", "tempfile.")
    path_events = frozenset({
        "os.remove", "os.rename", "os.rmdir", "os.mkdir", "os.chmod", "os.chown", "os.link", "os.symlink",
        "os.truncate", "os.utime", "os.listdir", "os.scandir", "os.walk", "os.fwalk", "os.chflags",
        "os.lchflags", "os.setxattr", "os.removexattr", "os.listxattr", "os.getxattr", "os.listdrives",
        "os.listmounts", "os.listvolumes",
    })

    def deny(event, detail=""):
        # Raising an exception instead would let the generated code catch it and keep trying.
        try:
            write(2, f"\nblocked by sandbox: {event} {detail}\n".encode("utf-8", "replace"))
        finally:
            exit_now(3)

    def inside(path, roots):
        try:
            real = normcase(realpath(fspath(path)))
        except errors:
            return False
        if not isinstance_(real, text):
            return False
        return any_([real == root or real.startswith(root.rstrip(separator) + separator) for root in roots])

    def guard(event, args):
        if event in blocked_events or event.startswith(blocked_prefixes):
            deny(event, repr_(args[0])[:200] if args else "")
        if event == "exec":
            if allowed_code and args[0] is allowed_code[0]:
                allowed_code.clear()
                return
            deny(event)
        if event == "open":
            path, mode, flags = (*args, None, None, None)[:3]
            if path is None or isinstance_(path, integer):
                return
            writing = isinstance_(mode, text) and any_([c in mode for c in "wax+"])
            writing = writing or bool_((flags or 0) & write_flags)
            if not inside(path, work if writing else readable):
                deny(event, repr_(path))
        elif event in path_events or event.startswith(path_prefixes):
            paths = [a for a in args if isinstance_(a, path_types)]
            if not paths and event not in ("os.listdir", "os.scandir"):  # those default to the work dir
                deny(event)
            for path in paths:
                if not inside(path, work):
                    deny(event, repr_(path))

    sys.addaudithook(guard)


def _finish(status):
    sys.stdout.flush()
    sys.stderr.flush()
    os._exit(status)  # skip atexit handlers and finalizers the generated code may have registered


_install_guard(CODE, _roots)
del _install_guard

namespace = {"__name__": "__main__"}
try:
    exec(CODE, namespace)
    prs = namespace.get("prs")
    if not isinstance(prs, _Presentation):
        prs = next((v for v in namespace.values() if isinstance(v, _Presentation)), None)
    if prs is None:
        print("generated code did not create a Presentation (expected a variable 'prs')", file=sys.stderr)
        _finish(1)
    prs.save(TARGET)
    print(f"saved {len(prs.slides)} slides")
except BaseException:
    traceback.print_exc()
    _finish(1)
_finish(0)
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
    except (SyntaxError, ValueError, RecursionError, MemoryError) as exc:
        return [f"Syntax error: {exc}"]
    validator = _Validator()
    try:
        validator.check(tree)
    except RecursionError:
        return ["Syntax error: code is nested too deeply"]
    return sorted(validator.problems)


class _Validator:
    def __init__(self) -> None:
        self.problems: set[str] = set()
        self._modules: dict[str, str] = {}  # local name -> module it refers to

    def check(self, tree: ast.Module) -> None:
        for node in ast.walk(tree):
            if isinstance(node, ast.Import | ast.ImportFrom):
                self._import(node)
            elif isinstance(node, ast.ClassDef) and any(
                isinstance(child, ast.Import | ast.ImportFrom) for child in ast.walk(node)
            ):
                # `class A: import enum` would make the module reachable as an attribute of A.
                self.problems.add("imports inside a class are not allowed")
        bases = {id(node.value) for node in ast.walk(tree) if isinstance(node, ast.Attribute)}
        for node in ast.walk(tree):
            self._node(node, is_base=id(node) in bases)

    # ----------------------------------------------------------------------------------- imports --
    def _import(self, node: ast.Import | ast.ImportFrom) -> None:
        if isinstance(node, ast.Import):
            for alias in node.names:
                if not _is_allowed_module(alias.name):
                    self.problems.add(f"import of '{alias.name}' is not allowed")
                    continue
                self._bind(alias.asname or alias.name.split(".")[0], alias.name if alias.asname else None)
            return
        module = node.module or ""
        if node.level or not _is_allowed_module(module):
            self.problems.add(f"import from '{module or '.'}' is not allowed")
            return
        for alias in node.names:
            member = _member(module, alias.name)
            if member is None:
                self.problems.add(f"import of '{alias.name}' from '{module}' is not allowed")
            elif member is not _VALUE:
                self._bind(alias.asname or alias.name, member)
            elif alias.asname:
                self._check_binding(alias.asname)

    def _bind(self, name: str, module: str | None) -> None:
        self._check_binding(name)
        module = module or name
        if self._modules.setdefault(name, module) != module:
            self.problems.add(f"'{name}' refers to two different modules")

    def _check_binding(self, name: str) -> None:
        if name.startswith("__"):
            self.problems.add(f"use of '{name}' is not allowed")

    # --------------------------------------------------------------------------------- everything --
    def _node(self, node: ast.AST, *, is_base: bool) -> None:
        if isinstance(node, ast.Name):
            if node.id in FORBIDDEN_NAMES or node.id.startswith("__"):
                self.problems.add(f"use of '{node.id}' is not allowed")
            if node.id in self._modules and not is_base:
                self.problems.add(f"module '{node.id}' can only be used as '{node.id}.<name>'")
        elif isinstance(node, ast.Attribute):
            self._attribute(node.attr)
            module = self._resolve_module(node.value)
            if module is not None:
                member = _member(module, node.attr)
                if member is None:
                    self.problems.add(f"use of '{module}.{node.attr}' is not allowed")
                elif member is not _VALUE and not is_base:
                    self.problems.add(f"module '{member}' can only be used as '{member}.<name>'")
        elif isinstance(node, ast.MatchClass):  # `case str(__class__=c)` reads attributes, too
            for attribute in node.kwd_attrs:
                self._attribute(attribute)
        elif isinstance(node, ast.Global | ast.Nonlocal | ast.AsyncFunctionDef | ast.Await):
            self.problems.add(f"'{type(node).__name__}' statements are not allowed")

    def _attribute(self, name: str) -> None:
        if name.startswith("_"):
            self.problems.add(f"access to private attribute '.{name}' is not allowed")
        elif name in FORBIDDEN_ATTRIBUTES:
            self.problems.add(f"call to '.{name}' is not allowed")

    def _resolve_module(self, node: ast.expr) -> str | None:
        """The module an expression refers to, or None if it is not a module (or not an allowed one)."""
        if isinstance(node, ast.Name):
            return self._modules.get(node.id)
        if isinstance(node, ast.Attribute) and (base := self._resolve_module(node.value)):
            member = _member(base, node.attr)
            return None if member is _VALUE else member
        return None


_VALUE = "<value>"


def _is_allowed_module(name: str) -> bool:
    if name == "pptx" or name in _STDLIB_NAMES:
        return True
    if not any(name == prefix or name.startswith(prefix + ".") for prefix in _PPTX_MODULES):
        return False
    try:
        importlib.import_module(name)
    except ImportError:
        return False
    return True


def _member(module: str, name: str) -> str | None:
    """What ``module.name`` is: the path of an allowed module, ``_VALUE`` for a usable name, else None."""
    if name.startswith("_"):
        return None
    if _is_allowed_module(f"{module}.{name}"):
        return f"{module}.{name}"
    value = getattr(importlib.import_module(module), name, None)
    if value is None or isinstance(value, ModuleType):
        return None
    if module in _STDLIB_NAMES:
        names = _STDLIB_NAMES[module]
        return _VALUE if names is None or name in names else None
    defined_in = getattr(value, "__module__", None) or ""
    return _VALUE if defined_in.split(".")[0] == "pptx" else None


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
    if "save" in code:
        try:
            code = strip_save_calls(code)
        except (SyntaxError, ValueError, RecursionError, MemoryError) as exc:
            raise UnsafeCodeError(f"Syntax error: {exc}") from exc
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
                # no_debug_ranges: tracebacks would otherwise compile source lines to place the ^^^ marks
                [
                    sys.executable,
                    "-I",
                    "-B",
                    "-X",
                    "no_debug_ranges",
                    "runner.py",
                    "generated_deck.py",
                    "deck.pptx",
                ],
                cwd=work,
                env=_minimal_env(work),
                stdin=subprocess.DEVNULL,
                capture_output=True,
                encoding="utf-8",
                errors="replace",
                timeout=timeout,
                check=False,
            )
        except subprocess.TimeoutExpired as exc:
            raise RuntimeError(f"Generated code timed out after {timeout}s") from exc
        if proc.returncode != 0 or not target.exists():
            blocked = [line for line in proc.stderr.splitlines() if line.startswith("blocked by sandbox")]
            if blocked:
                raise UnsafeCodeError("; ".join(dict.fromkeys(blocked)))
            detail = (proc.stderr or proc.stdout).strip()[-2000:]
            raise RuntimeError(f"Generated code failed (exit {proc.returncode}): {detail}")
        output_path.parent.mkdir(parents=True, exist_ok=True)
        output_path.write_bytes(target.read_bytes())
        return ExecutionResult(output_path, proc.stdout, proc.stderr)
