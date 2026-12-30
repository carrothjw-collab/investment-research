#!/usr/bin/env python3
"""공개 기사·보도자료 URL에서 실제 본문 도표/원본 이미지를 추출·저장한다 (차트 자체 생성 금지)."""
from __future__ import annotations

import html
import json
import pathlib
import re
import urllib.parse
import urllib.request

from PIL import Image

OUT_DIR = pathlib.Path("/Users/jeongwoo/Documents/GitHub/record to text/charts/20261214_originals")
OUT_DIR.mkdir(parents=True, exist_ok=True)

TARGETS = [
    ("memory_trendforce", "https://vertexaisearch.cloud.google.com/grounding-api-redirect/AUZIYQFxTDqqeIjnv7-UVdKnDyu8Us9Zy6O0LI5fngYunYd9OC5oBnNIaMvt9HxyUVuYm6u2Rw6NFuHy-mcLQBZw-0SzRRIi-1n1CHJBzq1V9kvWdAtP_MtKBu1mg6mpSBRBAbuxHtiSpOu0uAd3RK0QcTSVp5oB5Fw="),
    ("memory_counterpoint", "https://vertexaisearch.cloud.google.com/grounding-api-redirect/AUZIYQH5HoxV7iQmey11Pfn4U3XR3-T-3sGVFuel8PdJ_JH4xQKLQGBKH8J6BKSQqIoauX6jt2XKHa-Kj2jIugLrdVeuCa2Hh2OZW8jrNs7DWpgYHQ9Mz7DKicPSDRH1ZNNFMgubifSnAjH_MOXrZFXLs-7QS7tBiZ_agwLBVbVi-FgBiVlRUA=="),
    ("ess_thelec", "https://vertexaisearch.cloud.google.com/grounding-api-redirect/AUZIYQGNji6m0rthA6JOF3YEz0_anzxS2XIOt0K2tico5mhlhsVh1Nns6ZFhIjFbJuLqX9eC_VoIATILVxEiMD10ooaPG8NsZdrx62I-5GWxWWbiYZTkKj10D3bNvCPRrGzPwm6JSI5NyNEN9DxkscyLRA=="),
    ("pcb_thelec", "https://vertexaisearch.cloud.google.com/grounding-api-redirect/AUZIYQHgTFjYvEwgGrY5T3JcPqPnsK6ef72zWZjdwocDIB0t5ouZlUSVcfwBexHUm_4kLWZm2N5BX9LddBOw9QbHz5CGBP-RrqsDmZYAfQiwcpdtBJtYXDCoDKanT_9AZE-UW1GTbc5jcPBl6-4a39jX"),
    ("power_electimes", "https://vertexaisearch.cloud.google.com/grounding-api-redirect/AUZIYQFDv1RpCHnrnF--Tts6t4vaTV4EyONih2XrAOXLaefWXUPUIumiD1n2Iz1M88SBlp_sTiOSejhcK-9tsSU67PQ9lESVuEoJdZxG7N8HX2-SA6TPIvBDl0msgnKcrwIGTZF-NZM6h4EUg28BY_4_f4nVE24="),
    ("security_ahnlab", "https://vertexaisearch.cloud.google.com/grounding-api-redirect/AUZIYQFCho_8vNwnBsZLShjzgYi2VGm5c7D-YOITtWS8BLLCUG41h2nK0mAZCmeOHqsnwZI-IfTyMxEmt0iX6eYKtsTqCDnHMiwFfkCixGyPacGKczHJQ0s19E5aoxiZepwEbaC3IKous2308LI="),
    ("security_crowdstrike", "https://vertexaisearch.cloud.google.com/grounding-api-redirect/AUZIYQFvEw2_0EuBEg-XeU4vlBqSR8YiIaXMMzLJfvep879tqqUcmvFxzGNyy-yczMZvcZ2-1rrtX8k0gOhQIl1p0f6-uuBbgEIKriWq7Pfmm5DdNIqXpLPoAT9mnSYisuzZ4wL9r_O_0QSgeVjp48_QNZufI6xPoVtcEa7zrjs_C4qR9bfDCmjJ3KQD4EyckP_qLBkpkKdA_fUQImVMJO6q2az61CaeR-zmkmyBlzCh4Y8g5WQZ"),
]

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8",
    "Accept-Language": "ko-KR,ko;q=0.9,en-US;q=0.8,en;q=0.7",
}

SKIP_KEYWORDS = (
    "logo", "icon", "avatar", "banner", "ad_", "ads/", "sprite", "pixel",
    "favicon", "spinner", "loading", "btn_", "button", "footer", "header",
    "social", "share", "kakao", "naver", "facebook", "twitter", "youtube",
    "instagram", "doubleclick", "googlesyndication", ".svg", "data:image",
)


def fetch_url(url: str, timeout: int = 15) -> tuple[str, bytes, str]:
    req = urllib.request.Request(url, headers=HEADERS)
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return resp.geturl(), resp.read(), resp.headers.get("Content-Type", "")


def extract_candidate_images(base_url: str, html_text: str) -> list[str]:
    candidates: list[str] = []
    # 1. Body <img> tags (src, data-src, data-original)
    for m in re.finditer(r'<img\b[^>]+>', html_text, flags=re.IGNORECASE):
        tag = m.group(0)
        for attr in ("data-original", "data-src", "src"):
            am = re.search(rf'{attr}=["\']([^"\']+)["\']', tag, flags=re.IGNORECASE)
            if am:
                raw = html.unescape(am.group(1).strip())
                full = urllib.parse.urljoin(base_url, raw)
                if full.startswith("http") and not any(k in full.lower() for k in SKIP_KEYWORDS):
                    if full not in candidates:
                        candidates.append(full)
                break
    # 2. og:image fallback
    og = re.search(r'<meta[^>]+property=["\']og:image["\'][^>]+content=["\']([^"\']+)["\']', html_text, flags=re.IGNORECASE)
    if not og:
        og = re.search(r'<meta[^>]+content=["\']([^"\']+)["\'][^>]+property=["\']og:image["\']', html_text, flags=re.IGNORECASE)
    if og:
        full = urllib.parse.urljoin(base_url, html.unescape(og.group(1).strip()))
        if full.startswith("http") and full not in candidates and not any(k in full.lower() for k in SKIP_KEYWORDS):
            candidates.append(full)
    return candidates


def main() -> None:
    results = []
    for key, start_url in TARGETS:
        entry = {"key": key, "article_url": "", "saved": [], "error": ""}
        try:
            final_url, body, ctype = fetch_url(start_url)
            entry["article_url"] = final_url
            text = body.decode("utf-8", errors="ignore")
            imgs = extract_candidate_images(final_url, text)
            saved_count = 0
            for idx, img_url in enumerate(imgs[:12]):
                if saved_count >= 2:
                    break
                try:
                    _, img_bytes, img_ct = fetch_url(img_url, timeout=12)
                    if len(img_bytes) < 12000:
                        continue
                    ext = ".png" if "png" in img_ct.lower() else ".webp" if "webp" in img_ct.lower() else ".jpg"
                    tmp_path = OUT_DIR / f"{key}_{saved_count+1}{ext}"
                    tmp_path.write_bytes(img_bytes)
                    with Image.open(tmp_path) as im:
                        w, h = im.size
                        # Skip tiny thumbnails or extreme banners
                        if w < 380 or h < 200 or (w / max(h, 1)) > 5.0:
                            tmp_path.unlink(missing_ok=True)
                            continue
                        # Convert webp to png for broad Notion compatibility
                        if ext == ".webp":
                            png_path = tmp_path.with_suffix(".png")
                            im.convert("RGB").save(png_path, format="PNG")
                            tmp_path.unlink(missing_ok=True)
                            tmp_path = png_path
                        entry["saved"].append({
                            "path": str(tmp_path),
                            "img_url": img_url,
                            "width": w,
                            "height": h,
                            "bytes": tmp_path.stat().st_size,
                        })
                        saved_count += 1
                except Exception:
                    continue
        except Exception as exc:
            entry["error"] = str(exc)
        results.append(entry)
    print(json.dumps(results, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
