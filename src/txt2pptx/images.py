"""Safe access to the images an outline may reference.

Outlines come from LLMs and MCP clients, so ``image`` elements never contain free paths. They name a file that
is either in the configured images directory or was supplied with the request. Every picture is decoded and
re-encoded before it goes into a deck, which rejects malformed files, applies the camera rotation, drops
metadata such as GPS coordinates, and keeps decks small.
"""

from __future__ import annotations

import io
from collections.abc import Iterable
from dataclasses import dataclass
from pathlib import Path, PurePosixPath, PureWindowsPath

IMAGE_EXTENSIONS = (".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".webp")
_PIL_FORMATS = ("PNG", "JPEG", "GIF", "BMP", "TIFF", "WEBP")
MAX_IMAGE_BYTES = 25 * 1024 * 1024
MAX_IMAGE_PIXELS = 60_000_000
MAX_EDGE_PIXELS = 2560  # plenty for a full-screen slide on a 4K display
MAX_LISTED_IMAGES = 100


class ImageError(ValueError):
    """The referenced image does not exist or cannot be used."""


@dataclass
class LoadedImage:
    data: io.BytesIO
    width: int
    height: int


class ImageLibrary:
    """Images available to one deck: *files* supplied with the request, then the images *directory*."""

    def __init__(self, directory: Path | None = None, files: Iterable[Path] = ()):
        self._files = {p.name: p for p in files}
        self._directory = directory.resolve() if directory is not None and directory.is_dir() else None

    def names(self) -> list[str]:
        names = {name for name in self._files if name.lower().endswith(IMAGE_EXTENSIONS)}
        if self._directory:
            names |= {
                p.name
                for p in self._directory.iterdir()
                if p.suffix.lower() in IMAGE_EXTENSIONS and p.is_file()
            }
        return sorted(names)[:MAX_LISTED_IMAGES]

    def find(self, source: str) -> Path:
        """Resolve *source*, rejecting absolute paths, traversal and links that leave the directory."""
        if source in self._files:
            return self._files[source]
        relative = PurePosixPath(source.replace("\\", "/"))
        if relative.is_absolute() or PureWindowsPath(source).drive or ".." in relative.parts:
            raise ImageError(f"image {source!r} must be a file name inside the images directory")
        if self._directory and source:
            candidate = (self._directory / relative).resolve()
            if (
                candidate.is_relative_to(self._directory)
                and candidate.suffix.lower() in IMAGE_EXTENSIONS
                and candidate.is_file()
            ):
                return candidate
        available = ", ".join(self.names()[:10])
        raise ImageError(f"image {source!r} not found" + (f" (available: {available})" if available else ""))

    def load(self, source: str) -> LoadedImage:
        from PIL import Image, ImageOps

        path = self.find(source)
        size = path.stat().st_size
        if size > MAX_IMAGE_BYTES:
            raise ImageError(f"image {source!r} is too large ({size / 1e6:.0f} MB)")
        try:
            with Image.open(path, formats=_PIL_FORMATS) as opened:
                if opened.width * opened.height > MAX_IMAGE_PIXELS:
                    raise ImageError(f"image {source!r} has too many pixels ({opened.width}x{opened.height})")
                image = ImageOps.exif_transpose(opened)
                image = image.convert("RGBA" if image.has_transparency_data else "RGB")
        except ImageError:
            raise
        except Exception as exc:  # Pillow raises many types for malformed files
            raise ImageError(f"image {source!r} could not be read ({exc})") from exc
        image.thumbnail((MAX_EDGE_PIXELS, MAX_EDGE_PIXELS))
        data = io.BytesIO()
        if image.mode == "RGBA" or path.suffix.lower() in {".png", ".gif", ".bmp"}:
            image.save(data, "PNG", optimize=True)
        else:
            image.save(data, "JPEG", quality=88)
        data.seek(0)
        return LoadedImage(data, image.width, image.height)
