"""msix/Assets に画像が無いときだけ使う仮アイコン（Store提出用ではありません）"""
import sys
from pathlib import Path

from PIL import Image, ImageDraw

SIZES = {
    "Square150x150Logo.png": (150, 150),
    "Square44x44Logo.png": (44, 44),
    "StoreLogo.png": (50, 50),
    "Wide310x150Logo.png": (310, 150),
}

out = Path(sys.argv[1])
out.mkdir(parents=True, exist_ok=True)
for name, (w, h) in SIZES.items():
    path = out / name
    if path.exists():
        continue
    img = Image.new("RGBA", (w, h), (33, 150, 243, 255))
    draw = ImageDraw.Draw(img)
    m = min(w, h) // 5
    draw.rectangle([w // 2 - m, m, w // 2 + m, h - m], fill="white")
    img.save(path)
    print(f"placeholder: {name}")
