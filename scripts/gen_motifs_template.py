"""Safe image-generation template for editorial background & wireframe motifs.

NEVER hardcode API keys in this file!
Provide credentials via IMAGE_API_KEY env var or --config <path_to_local_txt>.
"""

import argparse
import base64
import json
import os
import re
import ssl
import urllib.request
from concurrent.futures import ThreadPoolExecutor, as_completed
from io import BytesIO
from PIL import Image

JOBS = [
    ("motif_light_ios.png", "1536x1024",
     "Ultra-minimal editorial presentation slide background on solid flat #F6F7F9 cool off-white canvas. "
     "ONLY in the far outer corners and top-right margin, add extremely delicate soft pale titanium-silver-blue "
     "ambient light wash and ultra-thin crisp hairline architectural concentric drafting arcs and tiny faint "
     "crosshair marks fading into #F6F7F9. Keep 75% center completely clean. NO text, NO objects, NO borders."),
    ("motif_light_and.png", "1536x1024",
     "Ultra-minimal editorial presentation slide background on solid flat #F6F7F9 cool off-white canvas. "
     "ONLY in the far outer bottom-right and top-right edges, add a subtle soft pale mint-emerald (#DFF4E7) "
     "wash and ultra-thin stepped rounded-square wireframe grid lines fading into #F6F7F9. NO text, NO icons."),
    ("motif_light_har.png", "1536x1024",
     "Ultra-minimal editorial presentation slide background on solid flat #F6F7F9 cool off-white canvas. "
     "ONLY along the far right and upper-right edges, add a subtle soft pale cobalt (#E0ECFF) luminous wash "
     "and ultra-thin wide elliptical latitude-longitude orbital arcs fading into #F6F7F9. NO text, NO objects."),
    ("motif_dark_wireframe.png", "1024x1024",
     "Ultra-minimal precision technical vector illustration isolated on pure solid #0B0F17 deep obsidian black "
     "background. A refined glowing-slate and sapphire-blue (#3B82F6 and #64748B) ultra-fine wireframe geodesic "
     "globe sphere surrounded by two tilted thin elliptical orbital rings and three tiny crisp 4-point sparkles. "
     "Generous pure #0B0F17 margin on all sides. Strictly NO text, NO letters, NO numbers."),
    ("motif_warm_compass.png", "1536x1024",
     "Ultra-minimal editorial monograph background paper texture on solid warm stone off-white #F2EFE9. "
     "Delicate fine-art rag paper micro-grain, faint hairline warm-taupe (#D8D0C4) compass circles and "
     "45-degree diagonal guide lines near upper-right fading invisibly into clean center. NO text, NO objects."),
]


def resolve_key(config_path=None):
    env_key = os.environ.get("IMAGE_API_KEY", "").strip()
    if env_key:
        return env_key
    if config_path and os.path.exists(config_path):
        with open(config_path, "r", encoding="utf-8") as f:
            m = re.search(r"(sk-[A-Za-z0-9_\-]+)", f.read())
            if m:
                return m.group(1)
    raise RuntimeError("Missing API key: set IMAGE_API_KEY or pass --config <file>.")


def generate_one(endpoint, model, api_key, out_dir, fname, size, prompt):
    ctx = ssl.create_default_context()
    body = json.dumps({"model": model, "prompt": prompt, "size": size, "n": 1}).encode("utf-8")
    req = urllib.request.Request(
        endpoint, data=body,
        headers={"Authorization": f"Bearer {api_key}", "Content-Type": "application/json", "User-Agent": "Mozilla/5.0"},
        method="POST",
    )
    with urllib.request.urlopen(req, timeout=120, context=ctx) as resp:
        item = json.loads(resp.read().decode("utf-8"))["data"][0]
    if item.get("b64_json"):
        raw = base64.b64decode(item["b64_json"])
    else:
        ureq = urllib.request.Request(item["url"], headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(ureq, timeout=60, context=ctx) as ir:
            raw = ir.read()
    im = Image.open(BytesIO(raw)).convert("RGB")
    out_path = os.path.join(out_dir, fname)
    im.save(out_path, "PNG", optimize=True)
    return fname, im.size


def main():
    p = argparse.ArgumentParser()
    p.add_argument("--config", help="Optional local text file containing sk-... API key")
    p.add_argument("--endpoint", default="https://keylinkclub.com/v1/images/generations")
    p.add_argument("--model", default="gpt-image-2.6-sunburst")
    p.add_argument("--out", default="./raw_motifs")
    args = p.parse_args()
    os.makedirs(args.out, exist_ok=True)
    key = resolve_key(args.config)
    with ThreadPoolExecutor(max_workers=5) as ex:
        futs = [ex.submit(generate_one, args.endpoint, args.model, key, args.out, f, s, pr) for f, s, pr in JOBS]
        for fut in as_completed(futs):
            print("OK", *fut.result())


if __name__ == "__main__":
    main()
