import numpy as np
import pytest
from PIL import Image
from logo_utils import remove_white_background, logo_to_bytes


@pytest.fixture
def white_bg_logo(tmp_path):
    img = Image.new('RGB', (100, 100), color=(255, 255, 255))
    pixels = img.load()
    for x in range(30, 70):
        for y in range(30, 70):
            pixels[x, y] = (27, 58, 107)  # navy blue center square
    path = str(tmp_path / 'test_logo.png')
    img.save(path)
    return path


def test_remove_white_background_returns_rgba(white_bg_logo):
    result = remove_white_background(white_bg_logo)
    assert result.mode == 'RGBA'


def test_white_pixels_become_transparent(white_bg_logo):
    result = remove_white_background(white_bg_logo)
    arr = np.array(result)
    assert arr[0, 0, 3] == 0  # corner was white → alpha=0


def test_dark_pixels_remain_opaque(white_bg_logo):
    result = remove_white_background(white_bg_logo)
    arr = np.array(result)
    assert arr[50, 50, 3] == 255  # center was navy → alpha=255


def test_logo_to_bytes_returns_png(white_bg_logo):
    result = logo_to_bytes(white_bg_logo)
    assert isinstance(result, bytes)
    assert result[:8] == b'\x89PNG\r\n\x1a\n'  # PNG magic bytes
