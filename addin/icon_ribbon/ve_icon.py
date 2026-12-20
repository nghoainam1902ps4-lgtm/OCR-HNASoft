"""Vẽ bộ icon ribbon (icons.js) thành các tấm ảnh PNG nhúng trong add-in: addin/src/HnaVB.Addin/icon.

Cần Microsoft Edge (chạy ẩn để vẽ SVG). Chỉ chạy lại khi sửa icons.js hoặc tam_anh.html; ảnh vẽ xong được lưu trong kho mã nguồn.
Mỗi mức phóng to màn hình một tấm, nền sáng và nền tối: ribbon_100.png, ribbon_100_toi.png, …; ten.txt: thứ tự các icon trong tấm ảnh.
"""
from __future__ import annotations

import os
import re
import subprocess
import tempfile
import time
from pathlib import Path

from PIL import Image

HERE = Path(__file__).resolve().parent
OUT = HERE.parent / "src" / "HnaVB.Addin" / "icon"
SCALES = (100, 125, 150, 200)


def names(block: str) -> list[str]:
    text = (HERE / "icons.js").read_text(encoding="utf-8")
    body = text[text.index(f"const {block} = {{"):]
    return re.findall(r"^  (\w+): \[", body[:body.index("\n};")], re.M)


def main() -> None:
    edge = next(p for p in (Path(os.environ.get(v, "")) / "Microsoft/Edge/Application/msedge.exe" for v in ("ProgramFiles(x86)", "ProgramFiles")) if p.is_file())
    big, small = names("LON"), names("NHO")
    OUT.mkdir(exist_ok=True)
    (OUT / "ten.txt").write_text("\n".join(["lon " + n for n in big] + ["nho " + n for n in small]) + "\n", encoding="utf-8", newline="\n")
    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as tmp:
        for s in SCALES:
            size = (len(big) * 32 * s // 100, (32 + 16 * ((len(small) + 21) // 22)) * s // 100)
            for dark in (False, True):
                shot = Path(tmp) / f"{s}{dark}.png"
                url = (HERE / "tam_anh.html").as_uri() + f"?s={s}" + ("&toi=1" if dark else "")
                subprocess.run([str(edge), "--headless=new", "--disable-gpu", "--hide-scrollbars", "--force-device-scale-factor=1", "--allow-file-access-from-files",
                                "--default-background-color=00000000", f"--user-data-dir={tmp}/edge{s}{dark}", "--window-size=1000,600", f"--screenshot={shot}", url], check=True, capture_output=True)
                for _ in range(100):                      # Edge trả về trước khi ghi xong ảnh
                    if shot.is_file() and shot.stat().st_size and shot.read_bytes().endswith(b"IEND\xaeB`\x82"):
                        break
                    time.sleep(0.1)
                img = Image.open(shot).convert("RGBA").crop((0, 0, *size))
                assert img.getbbox() and img.getpixel((size[0] - 1, size[1] - 1))[3] == 0, "nền ảnh không trong suốt"
                img.save(OUT / f"ribbon_{s}{'_toi' if dark else ''}.png", optimize=True)
    print(f"{len(big)} nut lon, {len(small)} muc menu -> {OUT}")


if __name__ == "__main__":
    main()
