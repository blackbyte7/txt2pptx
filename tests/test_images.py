import os

import pytest
from PIL import Image

from txt2pptx.images import MAX_EDGE_PIXELS, ImageError, ImageLibrary


@pytest.fixture
def library(tmp_path):
    folder = tmp_path / "images"
    (folder / "logos").mkdir(parents=True)
    Image.new("RGB", (60, 30), "red").save(folder / "photo.jpg")
    Image.new("RGBA", (20, 20), (0, 0, 0, 0)).save(folder / "logos" / "logo.png")
    (folder / "notes.txt").write_text("not an image")
    (tmp_path / "secret.png").write_bytes((folder / "photo.jpg").read_bytes())
    return ImageLibrary(folder)


def test_names_and_lookup(library, tmp_path):
    assert library.names() == ["photo.jpg"]
    assert library.find("photo.jpg").name == "photo.jpg"
    assert library.find("logos/logo.png") == library.find("logos\\logo.png")
    extra = tmp_path / "secret.png"
    assert ImageLibrary(files=[extra]).find("secret.png") == extra


@pytest.mark.parametrize(
    "source",
    [
        "../secret.png",
        "..\\secret.png",
        "/etc/passwd",
        "C:\\x.png",
        "C:x.png",
        "notes.txt",
        "nope.png",
        "",
        ".",
    ],
)
def test_nothing_outside_the_library_is_found(library, source):
    with pytest.raises(ImageError):
        library.find(source)


def test_absolute_path_to_a_real_image_is_rejected(library, tmp_path):
    with pytest.raises(ImageError):
        library.find(str(tmp_path / "secret.png"))


def test_symlink_out_of_the_directory_is_rejected(library, tmp_path):
    try:
        os.symlink(tmp_path / "secret.png", tmp_path / "images" / "link.png")
    except OSError:
        pytest.skip("symlinks need extra rights on this system")
    with pytest.raises(ImageError):
        library.find("link.png")


def test_large_images_are_scaled_down(tmp_path):
    Image.new("RGB", (6000, 3000)).save(tmp_path / "big.jpg")
    loaded = ImageLibrary(tmp_path).load("big.jpg")
    assert (loaded.width, loaded.height) == (MAX_EDGE_PIXELS, MAX_EDGE_PIXELS // 2)


def test_transparency_is_kept(library):
    with Image.open(library.load("logos/logo.png").data) as image:
        assert image.format == "PNG" and image.mode == "RGBA"


def test_malformed_and_disguised_files_are_rejected(tmp_path, monkeypatch):
    (tmp_path / "broken.png").write_bytes(b"\x89PNG\r\n\x1a\n garbage")
    # EPS would start Ghostscript; only plain raster formats are accepted, whatever the file is called.
    (tmp_path / "script.png").write_bytes(
        b"%!PS-Adobe-3.0 EPSF-3.0\n%%BoundingBox: 0 0 10 10\n%%EndComments\n"
    )
    library = ImageLibrary(tmp_path)
    for name in ("broken.png", "script.png"):
        with pytest.raises(ImageError, match="could not be read"):
            library.load(name)
    monkeypatch.setattr("txt2pptx.images.MAX_IMAGE_BYTES", 10)
    with pytest.raises(ImageError, match="too large"):
        library.load("broken.png")


def test_pixel_limit(tmp_path, monkeypatch):
    Image.new("RGB", (50, 50)).save(tmp_path / "a.png")
    monkeypatch.setattr("txt2pptx.images.MAX_IMAGE_PIXELS", 100)
    with pytest.raises(ImageError, match="too many pixels"):
        ImageLibrary(tmp_path).load("a.png")
