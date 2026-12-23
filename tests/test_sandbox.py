import pytest
from pptx import Presentation

from txt2pptx.sandbox import (
    UnsafeCodeError,
    _minimal_env,
    _run_guarded,
    execute_presentation_code,
    strip_save_calls,
    validate_code,
)

SAFE = """
from pptx import Presentation
from pptx.util import Inches, Pt
presentation = Presentation()
slide = presentation.slides.add_slide(presentation.slide_layouts[0])
slide.shapes.title.text = "Hello"
presentation.save("whatever.pptx")
"""


@pytest.mark.parametrize(
    "code",
    [
        "from os import system\nsystem('echo hi')",
        "import os as o\no.execl('/bin/sh', 'sh')",
        "import subprocess",
        "import pathlib\npathlib.Path('x').write_text('y')",
        "().__class__.__bases__[0].__subclasses__()",
        "getattr(object, 'x')",
        "open('/etc/passwd').read()",
        "eval('1+1')",
        "__builtins__['eval']('1')",
        "__import__('os')",
        "from . import x",
        "import importlib",
        "x = [c for c in ().__class__.__mro__]",
        "slide.shapes.add_picture('/etc/passwd', 0, 0)",
    ],
)
def test_validate_blocks_known_bypasses(code):
    assert validate_code(code), code


def test_validate_accepts_typical_pptx_code():
    assert validate_code(strip_save_calls(SAFE)) == []


def test_syntax_error_reported():
    assert "Syntax error" in validate_code("def (:")[0]


def test_strip_save_calls_keeps_blocks_valid():
    code = "try:\n    prs.save('a.pptx')\nexcept Exception:\n    pass\nprs.save('b')"
    stripped = strip_save_calls(code)
    assert "save" not in stripped
    compile(stripped, "x", "exec")


def test_minimal_env_has_no_secrets(monkeypatch):
    monkeypatch.setenv("OPENAI_API_KEY", "sk-secret")
    monkeypatch.setenv("AWS_SECRET_ACCESS_KEY", "aws")
    env = _minimal_env()
    assert "OPENAI_API_KEY" not in env and "AWS_SECRET_ACCESS_KEY" not in env


def test_execute_saves_presentation_regardless_of_variable_name(tmp_path):
    out = tmp_path / "out" / "deck.pptx"
    result = execute_presentation_code(SAFE, out, timeout=60)
    assert result.output_path == out
    assert Presentation(str(out)).slides[0].shapes.title.text == "Hello"


def test_execute_rejects_unsafe_code(tmp_path):
    with pytest.raises(UnsafeCodeError, match="not allowed"):
        execute_presentation_code("import socket", tmp_path / "x.pptx")


def test_execute_reports_runtime_errors(tmp_path):
    with pytest.raises(RuntimeError, match="ZeroDivisionError"):
        execute_presentation_code(
            "from pptx import Presentation\nprs = Presentation()\n1/0", tmp_path / "x.pptx"
        )


def test_execute_requires_a_presentation(tmp_path):
    with pytest.raises(RuntimeError, match="did not create a Presentation"):
        execute_presentation_code("x = 1", tmp_path / "x.pptx")


def test_execute_timeout(tmp_path):
    with pytest.raises(RuntimeError, match="timed out"):
        execute_presentation_code("while True:\n    pass", tmp_path / "x.pptx", timeout=2)


# ------------------------------------------------------------------ static: module-attribute escapes --


@pytest.mark.parametrize(
    "code",
    [
        "import typing\ntyping.sys.modules['os'].makedirs('x')",
        "import enum\nenum.sys.modules",
        "from pptx import api\napi.os.popen('whoami')",
        "from pptx.parts import image\nimage.io.FileIO('x', 'w')",
        "import collections\nx = collections.abc.Callable.__mro__",
        # modules imported by allowed modules, reached without the obvious attribute names
        "import enum\nenum.bltns.eval('1')",
        "from enum import bltns as b\nb.exec('x = 1')",
        "from typing import sys as s\ns.exit()",
        "from pptx.api import os as o\no.getcwd()",
        "from pptx.chart.xlsx import Workbook",
        "from math import *",
        # module objects must not be passed around, or their attributes could not be checked
        "import enum\nm = enum",
        "import enum\ndef f(m=enum): ...",
        "import pptx.util\nx = [pptx.util]",
        "class A:\n    import enum\nA.enum",
        "import enum as e, math as e",
        # evaluation of strings, e.g. through annotations
        "import typing\ndef f(x: '1 + 1'): ...\ntyping.get_type_hints(f)",
        "from typing import get_type_hints",
        "from typing import ForwardRef",
        "from collections import namedtuple",
        # attribute access and name binding through other syntax
        "match 'a':\n    case str(__class__=c): ...",
        "from typing import Any as __builtins__",
        "x = '\0'",
    ],
)
def test_validate_blocks_module_attribute_escapes(code):
    assert validate_code(code), code


@pytest.mark.parametrize(
    "code",
    [
        "import pptx\nfrom pptx.util import Inches\nprs = pptx.Presentation()\npptx.util.Pt(3)",
        "import pptx.util as u\nu.Inches(1)",
        "from pptx.chart.data import CategoryChartData, XyChartData, BubbleChartData",
        "from pptx.enum.text import PP_ALIGN, MSO_ANCHOR, MSO_AUTO_SIZE, MSO_VERTICAL_ANCHOR",
        "from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR, MSO_AUTO_SHAPE_TYPE",
        "from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION",
        "from pptx.enum.dml import MSO_THEME_COLOR\nfrom pptx.dml.color import RGBColor",
        "import datetime as dt\ndt.datetime.now().strftime('%Y')\ndt.date.today()",
        "import math\nmath.pi * math.sqrt(2)",
        "from collections import Counter, OrderedDict, defaultdict\nfrom collections.abc import Iterable",
        "from typing import Any, Dict, List, Optional\nfrom enum import Enum\nimport json\njson.dumps({})",
        "def f():\n    from pptx.util import Pt\n    return Pt(1)",
    ],
)
def test_validate_accepts_common_imports(code):
    assert validate_code(code) == []


# These rebind what an earlier guard looked up at call time. Generated code gets here only if it has already
# defeated the static checks.
_TAMPERING = """
import typing
from pptx import Presentation
prs = Presentation()
main = typing.sys.modules["__main__"]
for name in list(vars(main)):
    if callable(vars(main)[name]) and name not in ("print",):
        setattr(main, name, lambda *a, **k: None)
builtins = typing.sys.modules["builtins"]
builtins.isinstance = lambda *a: False
builtins.any = lambda *a: True
os = typing.sys.modules["os"]
os._exit = lambda *a: None
open({outside!r}, "w").write("x")
"""


def test_runtime_guard_cannot_be_replaced(tmp_path):
    outside = tmp_path / "escaped"
    with pytest.raises(UnsafeCodeError, match="blocked by sandbox: open"):
        _run_guarded(_TAMPERING.format(outside=str(outside)), tmp_path / "out.pptx", timeout=60)
    assert not outside.exists()


def test_string_annotations_are_not_evaluated(tmp_path):
    outside = tmp_path / "escaped"
    payload = f"open({str(outside)!r}, 'w').write('x')"
    code = f"import typing\ndef f(x: {payload!r}): ...\ntyping.get_type_hints(f)"
    with pytest.raises(UnsafeCodeError, match="blocked by sandbox: compile"):
        _run_guarded(code, tmp_path / "out.pptx", timeout=60)
    assert not outside.exists()


# --------------------------------------------- runtime guard (static validation deliberately skipped) --

_PRELUDE = (
    "import typing\nfrom pptx import Presentation\nprs = Presentation()\nos = typing.sys.modules['os']\n"
)


@pytest.mark.parametrize(
    ("name", "payload"),
    [
        ("mkdir outside", "os.makedirs({outside!r}, exist_ok=True)"),
        ("write outside", "open({outside!r}, 'w').write('x')"),
        ("read outside", "open({secret!r}).read()"),
        ("pptx reads outside", "Presentation({secret!r})"),
        ("list outside", "os.listdir({outside_parent!r})"),
        ("subprocess", "__import__('subprocess').run(['whoami'])"),
        ("preloaded subprocess", "os.spawnl(os.P_WAIT, 'cmd', 'cmd')"),
        ("swallowed violation", "try:\n    open({secret!r}).read()\nexcept Exception:\n    pass"),
        ("os.system", "os.system('whoami')"),
        ("popen", "os.popen('whoami')"),
        ("network", "__import__('socket').create_connection(('example.com', 80))"),
        ("ctypes", "__import__('ctypes')"),
        ("env change", "os.putenv('X', '1')"),
        ("remove hook via frames", "typing.sys._getframe()"),
        ("remove hook via gc", "import gc\ngc.get_objects()"),
        ("lazy import", "import wave"),
        ("eval", "eval('1 + 1')"),
        ("exit code", "import atexit\natexit.register(print)\nopen({secret!r})"),
    ],
)
def test_runtime_guard_blocks_escapes(tmp_path, name, payload):
    secret = tmp_path / "secret.pptx"
    secret.write_bytes(b"top secret")
    outside = tmp_path / "escaped"
    code = _PRELUDE + payload.format(outside=str(outside), secret=str(secret), outside_parent=str(tmp_path))
    with pytest.raises(UnsafeCodeError, match="blocked by sandbox"):
        _run_guarded(code, tmp_path / "out.pptx", timeout=60)
    assert not outside.exists()


def test_runtime_guard_allows_real_decks(tmp_path):
    code = """
import math
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches, Pt
prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
slide = prs.slides.add_slide(prs.slide_layouts[5])
slide.shapes.title.text = "Revenue"
data = CategoryChartData()
data.categories = ["Q1", "Q2", "Q3"]
data.add_series("2026", [1.5, 2.0, math.sqrt(9)])
slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(2), Inches(6), Inches(4), data)
table = slide.shapes.add_table(2, 2, Inches(8), Inches(2), Inches(4), Inches(1)).table
table.cell(0, 0).text = "Region"
table.cell(0, 0).text_frame.paragraphs[0].runs[0].font.color.rgb = RGBColor.from_string("FF0000")
"""
    result = _run_guarded(code, tmp_path / "deck.pptx", timeout=60)
    deck = Presentation(str(result.output_path))
    assert any(s.has_chart for s in deck.slides[0].shapes)


def test_minimal_env_redirects_temp(tmp_path):
    env = _minimal_env(tmp_path)
    assert env["TEMP"] == env["TMP"] == env["TMPDIR"] == str(tmp_path)
