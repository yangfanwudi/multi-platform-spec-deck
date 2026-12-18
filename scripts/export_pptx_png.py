"""Export selected PPTX slides to 1920x1080 PNG via Microsoft PowerPoint COM (Windows).

Usage:
  python export_pptx_png.py "input.pptx" "output_dir" 1,2,3,4,5,6,7,8,9,10,11
"""

import os
import sys
import time
import win32com.client


def export_slides(pptx_path, out_dir, slide_indices, width=1920, height=1080):
    os.makedirs(out_dir, exist_ok=True)
    ppt = win32com.client.DispatchEx("PowerPoint.Application")
    prs = None
    try:
        prs = ppt.Presentations.Open(os.path.abspath(pptx_path), ReadOnly=True, Untitled=False, WithWindow=False)
        time.sleep(0.5)
        for idx in slide_indices:
            out_png = os.path.join(out_dir, f"{idx:02d}.png")
            last_err = None
            for _ in range(5):
                try:
                    prs.Slides(idx).Export(out_png, "PNG", width, height)
                    print(f"EXPORTED {out_png} ({os.path.getsize(out_png)} bytes)")
                    last_err = None
                    break
                except Exception as exc:
                    last_err = exc
                    time.sleep(0.6)
            if last_err is not None:
                raise last_err
    finally:
        if prs is not None:
            try:
                prs.Close()
            except Exception:
                pass
        try:
            ppt.Quit()
        except Exception:
            pass


if __name__ == "__main__":
    if len(sys.argv) < 4:
        print("Usage: python export_pptx_png.py <input.pptx> <out_dir> <1,2,3...>")
        sys.exit(1)
    indices = [int(x.strip()) for x in sys.argv[3].split(",") if x.strip()]
    export_slides(sys.argv[1], sys.argv[2], indices)
