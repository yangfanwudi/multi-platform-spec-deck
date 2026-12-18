"""Reproducible 16:9 background fitting, wireframe-to-alpha, and studio feathering."""

import argparse
import os
import numpy as np
from PIL import Image, ImageOps


def fit_bg(src_path, dst_path, size=(1920, 1080), quality=93):
    with Image.open(src_path).convert("RGB") as im:
        fitted = ImageOps.fit(im, size, method=Image.Resampling.LANCZOS)
        fitted.save(dst_path, "JPEG", quality=quality, optimize=True)


def dark_glow_to_alpha(src_path, dst_path, bg_rgb=(11, 15, 23), scale_alpha=0.85, pad=24):
    """Convert dark-canvas wireframe/glow art into lossless transparent RGBA."""
    with Image.open(src_path).convert("RGB") as im:
        arr = np.asarray(im, dtype=np.float32)
    diff = np.clip(arr - np.array(bg_rgb, dtype=np.float32), 0.0, 255.0)
    strength = np.max(diff, axis=2)
    alpha_full = np.clip((strength - 5.0) / 145.0, 0.0, 1.0) ** 0.85
    ys, xs = np.where(alpha_full > 0.03)
    y0, y1 = max(0, ys.min() - pad), min(arr.shape[0], ys.max() + pad)
    x0, x1 = max(0, xs.min() - pad), min(arr.shape[1], xs.max() + pad)
    sub_diff = diff[y0:y1, x0:x1]
    sub_a = alpha_full[y0:y1, x0:x1]
    rgb = np.zeros_like(sub_diff)
    mask = sub_a > 0.02
    for c in range(3):
        rgb[:, :, c][mask] = np.clip(sub_diff[:, :, c][mask] / np.maximum(sub_a[mask], 0.18), 0, 255)
    rgba = np.zeros((sub_a.shape[0], sub_a.shape[1], 4), dtype=np.uint8)
    rgba[:, :, :3] = rgb.astype(np.uint8)
    rgba[:, :, 3] = np.clip(sub_a * scale_alpha * 255.0, 0, 255).astype(np.uint8)
    Image.fromarray(rgba, mode="RGBA").save(dst_path, "PNG")


def feather_render(src_path, dst_path, bg_rgb=(246, 247, 249), thresh=10.0, soft=26.0, edge_frac=0.04):
    """Feather uniform light or dark studio renders to transparent edges."""
    arr = np.asarray(Image.open(src_path).convert("RGB"), dtype=np.float32)
    dist = np.linalg.norm(arr - np.array(bg_rgb, dtype=np.float32), axis=2)
    a = np.clip((dist - thresh) / soft, 0.0, 1.0)
    h, w = a.shape
    fx = np.minimum(np.arange(w), w - 1 - np.arange(w)) / max(w * edge_frac, 1.0)
    fy = np.minimum(np.arange(h), h - 1 - np.arange(h)) / max(h * edge_frac, 1.0)
    edge = np.clip(np.minimum(fy[:, None], fx[None, :]), 0.0, 1.0)
    a = np.where(dist < 38.0, a * edge, a)
    rgba = np.zeros((h, w, 4), dtype=np.uint8)
    rgba[:, :, :3] = arr.astype(np.uint8)
    rgba[:, :, 3] = (a * 255.0).astype(np.uint8)
    Image.fromarray(rgba, mode="RGBA").save(dst_path, "PNG")


def main():
    p = argparse.ArgumentParser()
    p.add_argument("--src", required=True, help="Directory containing raw generated PNGs")
    p.add_argument("--out", required=True, help="Output directory for prepared assets")
    args = p.parse_args()
    os.makedirs(args.out, exist_ok=True)
    for src_name, dst_name in [
        ("motif_light_ios.png", "bg_ios.jpg"),
        ("motif_light_and.png", "bg_and.jpg"),
        ("motif_light_har.png", "bg_har.jpg"),
        ("motif_warm_compass.png", "bg_warm.jpg"),
    ]:
        sp = os.path.join(args.src, src_name)
        if os.path.exists(sp):
            fit_bg(sp, os.path.join(args.out, dst_name))
            print("BG:", dst_name)
    wf = os.path.join(args.src, "motif_dark_wireframe.png")
    if os.path.exists(wf):
        dark_glow_to_alpha(wf, os.path.join(args.out, "globe_crisp.png"), scale_alpha=0.85)
        dark_glow_to_alpha(wf, os.path.join(args.out, "globe_ghost.png"), scale_alpha=0.36)
        print("ALPHA: globe_crisp.png, globe_ghost.png")


if __name__ == "__main__":
    main()
