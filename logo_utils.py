import io
import numpy as np
from PIL import Image


def remove_white_background(path: str, threshold: int = 240) -> Image.Image:
    img = Image.open(path).convert('RGBA')
    arr = np.array(img)
    r, g, b = arr[:, :, 0], arr[:, :, 1], arr[:, :, 2]
    white_mask = (r > threshold) & (g > threshold) & (b > threshold)
    arr[white_mask, 3] = 0
    return Image.fromarray(arr)


def logo_to_bytes(path: str) -> bytes:
    img = remove_white_background(path)
    buf = io.BytesIO()
    img.save(buf, format='PNG')
    buf.seek(0)
    return buf.read()
