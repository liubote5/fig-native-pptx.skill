#!/usr/bin/env python3
"""Extract tight-cropped transparent RGBA PNG sprites from white-background illustrations.

Uses border flood-fill so interior white fills (such as white vehicles, buildings,
roofs, or panels) are preserved intact while exterior solid white backgrounds become
transparent. Optionally keeps only the largest connected foreground component
(--keep-largest) to drop stray disconnected specks.
"""

from __future__ import annotations

import argparse
from pathlib import Path
import cv2
import numpy as np


def extract_transparent_png(
    src_path: Path,
    dst_path: Path,
    white_thresh: int = 242,
    pad: int = 4,
    flip_h: bool = False,
    keep_largest: bool = False,
) -> tuple[int, int]:
    bgr = cv2.imread(str(src_path), cv2.IMREAD_COLOR)
    if bgr is None:
        raise FileNotFoundError(f"Could not read image: {src_path}")
    if flip_h:
        bgr = cv2.flip(bgr, 1)
    h, w = bgr.shape[:2]

    is_white = (
        (bgr[:, :, 0] >= white_thresh)
        & (bgr[:, :, 1] >= white_thresh)
        & (bgr[:, :, 2] >= white_thresh)
    ).astype(np.uint8)

    ff = is_white.copy()
    ff_mask = np.zeros((h + 2, w + 2), dtype=np.uint8)
    for x in range(w):
        if ff[0, x] == 1:
            cv2.floodFill(ff, ff_mask, (x, 0), 2)
        if ff[h - 1, x] == 1:
            cv2.floodFill(ff, ff_mask, (x, h - 1), 2)
    for y in range(h):
        if ff[y, 0] == 1:
            cv2.floodFill(ff, ff_mask, (0, y), 2)
        if ff[y, w - 1] == 1:
            cv2.floodFill(ff, ff_mask, (w - 1, y), 2)

    alpha = np.where(ff == 2, 0, 255).astype(np.uint8)

    if keep_largest:
        num_labels, labels, stats, _ = cv2.connectedComponentsWithStats((alpha > 50).astype(np.uint8))
        if num_labels > 1:
            largest_lbl = 1 + int(np.argmax(stats[1:, cv2.CC_STAT_AREA]))
            alpha = np.where(labels == largest_lbl, alpha, 0).astype(np.uint8)

    # Anti-alias 1-pixel outer boundary halo
    kernel3 = np.ones((3, 3), np.uint8)
    eroded = cv2.erode(alpha, kernel3, iterations=1)
    edge = (alpha > 0) & (eroded == 0)
    gray_final = cv2.cvtColor(bgr, cv2.COLOR_BGR2GRAY)
    alpha = np.where(
        edge & (gray_final > 215),
        np.clip((255 - gray_final) * 6, 0, 255).astype(np.uint8),
        alpha,
    )

    ys, xs = np.where(alpha > 10)
    if len(ys) == 0:
        raise RuntimeError(f"No foreground pixels remained for {src_path}")
    y0, y1 = max(0, int(ys.min()) - pad), min(h, int(ys.max()) + pad + 1)
    x0, x1 = max(0, int(xs.min()) - pad), min(w, int(xs.max()) + pad + 1)

    rgba = np.dstack([bgr[y0:y1, x0:x1], alpha[y0:y1, x0:x1]])
    dst_path.parent.mkdir(parents=True, exist_ok=True)
    cv2.imwrite(str(dst_path), rgba)
    return rgba.shape[1], rgba.shape[0]


def main() -> None:
    ap = argparse.ArgumentParser(description="Extract transparent RGBA PNG sprite from white background.")
    ap.add_argument("src", type=Path, help="Input image path")
    ap.add_argument("dst", type=Path, help="Output RGBA PNG path")
    ap.add_argument("--white-thresh", type=int, default=242, help="RGB threshold for white background (default 242)")
    ap.add_argument("--pad", type=int, default=4, help="Pixel padding around tight crop (default 4)")
    ap.add_argument("--flip-h", action="store_true", help="Flip horizontally before saving")
    ap.add_argument("--keep-largest", action="store_true", help="Keep only the largest connected foreground component")
    args = ap.parse_args()

    out_w, out_h = extract_transparent_png(
        args.src,
        args.dst,
        white_thresh=args.white_thresh,
        pad=args.pad,
        flip_h=args.flip_h,
        keep_largest=args.keep_largest,
    )
    print(f"Saved {args.dst} ({out_w}x{out_h} RGBA)")


if __name__ == "__main__":
    main()
