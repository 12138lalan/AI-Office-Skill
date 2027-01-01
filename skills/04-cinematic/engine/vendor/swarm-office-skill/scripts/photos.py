"""Photo support: EXIF-corrected, center-cropped, cached for repeat frames."""

from functools import lru_cache
from pathlib import Path

from PIL import Image, ImageOps


@lru_cache(maxsize=96)
def _crop(path, mtime, width, height, scale):
    with Image.open(path) as im:
        im = ImageOps.exif_transpose(im)
        if im.mode != "RGB":
            im = im.convert("RGB")
        target = (max(1, round(width * scale)), max(1, round(height * scale)))
        return ImageOps.fit(im, target, Image.Resampling.LANCZOS, centering=(0.5, 0.42))


def picture(src, width, height, scale=1):
    path = Path(src).resolve()
    return _crop(str(path), path.stat().st_mtime, width, height, scale).copy()
