"""Visual templates (colors, fonts, slide geometry).

Built-in templates ship inside the package (``builtin_templates/*.json``). Additional templates can be
dropped into the directory configured via ``TXT2PPTX_TEMPLATES_DIR``; a user template with the same name
overrides the built-in one. Templates are never written to disk implicitly.

A template in that directory is either a ``.json`` file or a PowerPoint file (``.potx``/``.pptx``), whose
slide master is then used. A ``.json`` file with the same name as a PowerPoint file adds settings to it.
"""

from __future__ import annotations

import copy
import json
import logging
import re
from importlib import resources
from pathlib import Path
from typing import Any

from pydantic import BaseModel, ConfigDict, Field, PrivateAttr, ValidationError, field_validator

from txt2pptx.colors import extend_palette
from txt2pptx.master import (
    DEFAULT_MAX_BYTES,
    LAYOUT_KINDS,
    MASTER_EXTENSIONS,
    MasterError,
    MasterFile,
    load_master,
)
from txt2pptx.schemas import describe_validation_error

logger = logging.getLogger(__name__)

ASPECT_RATIOS = ("16:9", "4:3")
_HEX = re.compile(r"^#?[0-9A-Fa-f]{6}$")


class UnknownTemplateError(ValueError):
    pass


class FontSpec(BaseModel):
    model_config = ConfigDict(extra="ignore")

    name: str = "Calibri"
    size: float = Field(18, gt=4, le=120)
    bold: bool = False
    italic: bool = False


class TemplateColors(BaseModel):
    model_config = ConfigDict(extra="allow")

    background: str = "#FFFFFF"
    text: str = "#1F2937"
    title: str | None = None
    accent1: str = "#2563EB"
    accent2: str = "#0EA5E9"
    accent3: str = "#10B981"
    accent4: str = "#F59E0B"
    accent5: str | None = None  # derived from the other colors when unset
    accent6: str | None = None
    text_light: str = "#6B7280"
    surface: str = "#FFFFFF"
    surface_alt: str = "#F3F4F6"
    on_accent: str = "#FFFFFF"

    @field_validator("*")
    @classmethod
    def _valid_hex(cls, value: str | None) -> str | None:
        if value is None:
            return value
        if not isinstance(value, str) or not _HEX.match(value):
            raise ValueError(f"invalid color {value!r}; expected #RRGGBB")
        return value if value.startswith("#") else f"#{value}"

    def series_palette(self, size: int = 12) -> list[str]:
        """Distinguishable chart colors: the accents, then shades and hues derived from them."""
        accents = [self.accent1, self.accent2, self.accent3, self.accent4]
        accents += [c for c in (self.accent5, self.accent6) if c]
        return extend_palette(accents, self.background, size)


class TemplateFonts(BaseModel):
    model_config = ConfigDict(extra="ignore")

    heading: FontSpec = Field(default_factory=lambda: FontSpec(size=36, bold=True))
    body: FontSpec = Field(default_factory=lambda: FontSpec(size=18))

    @field_validator("heading", "body", mode="before")
    @classmethod
    def _font_name_shorthand(cls, value: Any) -> Any:
        return {"name": value} if isinstance(value, str) else value


class Template(BaseModel):
    model_config = ConfigDict(extra="ignore", populate_by_name=True)

    name: str
    description: str = ""
    aspect_ratio: str = "16:9"
    colors: TemplateColors = Field(default_factory=TemplateColors)
    fonts: TemplateFonts = Field(default_factory=TemplateFonts, alias="font")
    layouts: dict[str, int | str] = Field(
        default_factory=dict, description="Kind of slide -> name or index of the slide layout to use for it."
    )
    # Not a field: neither JSON files nor overrides from a request may choose which file is opened.
    _master: MasterFile | None = PrivateAttr(None)

    @property
    def master(self) -> MasterFile | None:
        """The PowerPoint file that defines the design, if it does not come from JSON."""
        return self._master

    @field_validator("aspect_ratio")
    @classmethod
    def _supported_ratio(cls, value: str) -> str:
        if value not in ASPECT_RATIOS:
            raise ValueError(f"expected one of {', '.join(ASPECT_RATIOS)}")
        return value

    @classmethod
    def from_master(cls, master: MasterFile, data: dict[str, Any]) -> Template:
        """Validate *data* as the settings for a design that comes from a PowerPoint file."""
        data = dict(data)
        ratio = data.pop("aspect_ratio", master.aspect_ratio)
        if ratio != master.aspect_ratio:
            raise ValueError(f"aspect_ratio is defined by {master.filename} ({master.aspect_ratio})")
        template = cls.model_validate(data)
        for kind, reference in template.layouts.items():
            if kind not in LAYOUT_KINDS:
                raise ValueError(f"layouts: unknown kind {kind!r}. Expected: {', '.join(LAYOUT_KINDS)}")
            master.layout_index(reference)
        template = template.model_copy(update={"aspect_ratio": master.aspect_ratio})
        template._master = master
        return template


class TemplateInfo(BaseModel):
    name: str
    description: str
    aspect_ratio: str
    colors: dict[str, str]


class TemplateManager:
    """Loads, lists and customizes templates."""

    def __init__(self, user_templates_dir: Path | None = None, *, max_master_bytes: int = DEFAULT_MAX_BYTES):
        self.user_templates_dir = user_templates_dir
        self.max_master_bytes = max_master_bytes
        self._templates: dict[str, Template] = {}
        self._rejected: dict[str, str] = {}
        self._load_builtin()
        if user_templates_dir:
            self._load_dir(user_templates_dir)

    # ------------------------------------------------------------------------------------ loading --
    def _load_builtin(self) -> None:
        package_dir = resources.files("txt2pptx") / "builtin_templates"
        for entry in sorted(package_dir.iterdir(), key=lambda p: p.name):
            if entry.name.endswith(".json"):
                self._register(entry.name[:-5], entry.read_text(encoding="utf-8"), source="built-in")

    def _load_dir(self, directory: Path) -> None:
        if not directory.is_dir():
            logger.warning("Templates directory %s does not exist; ignoring.", directory)
            return
        files = sorted(p for p in directory.iterdir() if p.is_file() and not p.name.startswith("~$"))
        masters: dict[str, Path] = {}
        for path in files:  # "~$name.potx" is PowerPoint's lock file for an open "name.potx"
            if path.suffix.lower() in MASTER_EXTENSIONS and masters.setdefault(path.stem, path) != path:
                logger.warning("Ignoring template %s, because %s exists", path, masters[path.stem].name)
        settings = {p.stem: p for p in files if p.suffix.lower() == ".json"}
        for stem in sorted(masters.keys() | settings.keys()):
            source = settings.get(stem)
            try:
                raw = source.read_text(encoding="utf-8-sig") if source else "{}"
                master = load_master(masters[stem], self.max_master_bytes) if stem in masters else None
            except (OSError, UnicodeDecodeError, MasterError) as exc:
                reason = exc.strerror if isinstance(exc, OSError) else None  # without the full path
                self._reject(stem, reason or str(exc), source=str(masters.get(stem, source)))
                continue
            self._register(stem, raw, source=str(source or masters[stem]), master=master)

    def _register(self, stem: str, raw: str, *, source: str, master: MasterFile | None = None) -> None:
        try:
            data = json.loads(raw)
        except ValueError as exc:
            self._reject(stem, f"not valid JSON ({exc})", source=source)
            return
        try:
            if isinstance(data, dict):
                data.setdefault("name", stem)
            if master and isinstance(data, dict):
                design = {
                    "description": f"PowerPoint master {master.filename}",
                    "colors": master.colors,
                    "fonts": master.fonts,
                }
                template = Template.from_master(master, _deep_merge(design, _normalise_overrides(data)))
            else:
                template = Template.model_validate(data)
        except ValidationError as exc:
            self._reject(stem, describe_validation_error(exc), source=source)
            return
        except ValueError as exc:
            self._reject(stem, str(exc), source=source)
            return
        self._templates[template.name] = template
        logger.debug("Loaded template %r from %s", template.name, source)

    def _reject(self, stem: str, reason: str, *, source: str) -> None:
        logger.warning("Skipping template %s: %s", source, reason)
        self._rejected[stem] = reason

    # ------------------------------------------------------------------------------------- access --
    def names(self) -> list[str]:
        return list(self._templates)

    def list_templates(self) -> list[TemplateInfo]:
        return [
            TemplateInfo(
                name=t.name,
                description=t.description,
                aspect_ratio=t.aspect_ratio,
                colors=t.colors.model_dump(exclude_none=True),
            )
            for t in self._templates.values()
        ]

    def get(self, name: str) -> Template:
        try:
            return self._templates[name].model_copy(deep=True)
        except KeyError:
            problem = (
                f"Template {name!r} could not be loaded: {self._rejected[name]}"
                if name in self._rejected
                else ""
            )
            raise UnknownTemplateError(
                f"{problem or f'Unknown template {name!r}'}. Available: {', '.join(self.names())}"
            ) from None

    def customize(self, name: str, overrides: dict[str, Any] | None) -> Template:
        """Return a validated copy of template *name* with *overrides* deep-merged in."""
        base = self.get(name)
        if not overrides:
            return base
        merged = _deep_merge(base.model_dump(by_alias=False), _normalise_overrides(overrides))
        merged["name"] = f"{base.name}_custom"
        try:
            return (
                Template.from_master(base.master, merged) if base.master else Template.model_validate(merged)
            )
        except ValidationError as exc:
            raise ValueError(f"Invalid template customization: {describe_validation_error(exc)}") from exc
        except ValueError as exc:
            raise ValueError(f"Invalid template customization: {exc}") from exc


def _normalise_overrides(overrides: dict[str, Any]) -> dict[str, Any]:
    result = copy.deepcopy(overrides)
    if "font" in result and "fonts" not in result:
        result["fonts"] = result.pop("font")
    fonts = result.get("fonts")
    if isinstance(fonts, dict):
        for role, spec in list(fonts.items()):
            if isinstance(spec, str):
                fonts[role] = {"name": spec}
    return result


def _deep_merge(base: dict[str, Any], overrides: dict[str, Any]) -> dict[str, Any]:
    out = copy.deepcopy(base)
    for key, value in overrides.items():
        if isinstance(value, dict) and isinstance(out.get(key), dict):
            out[key] = _deep_merge(out[key], value)
        else:
            out[key] = value
    return out
