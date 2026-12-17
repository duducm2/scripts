"""Slice Gemini Web 3x3 / 2x2 grocery sprite sheets into 256x256 transparent RGBA icons."""

from __future__ import annotations

import argparse
import json
import shutil
import sys
import tempfile
from pathlib import Path
from typing import Any

import cv2
import numpy as np
from PIL import Image, ImageDraw, ImageFont

SUPPORTED_EXTS = (".png", ".webp", ".jpg", ".jpeg")
CANVAS_SIZE = 256
INNER_BOX = 228


def _default_dirs() -> tuple[Path, Path]:
    script_dir = Path(__file__).resolve().parent
    icon_dir = script_dir.parent / "data" / "attachments" / "grocery-icons"
    sheet_dir = icon_dir / "_gemini_sheets"
    return icon_dir, sheet_dir


def detect_bg_rgb(rgb: np.ndarray) -> np.ndarray:
    """Estimate flat background RGB color from image border strips."""
    h, w, _ = rgb.shape
    pad = max(2, min(14, h // 24, w // 24))
    strips = [
        rgb[:pad, :, :].reshape(-1, 3),
        rgb[-pad:, :, :].reshape(-1, 3),
        rgb[:, :pad, :].reshape(-1, 3),
        rgb[:, -pad:, :].reshape(-1, 3),
    ]
    border = np.concatenate(strips, axis=0)
    return np.median(border, axis=0).astype(np.float32)


def find_grid_cuts(
    rgb: np.ndarray, bg_rgb: np.ndarray, rows: int, cols: int
) -> tuple[list[int], list[int]]:
    """Find horizontal and vertical cut coordinates near nominal grid lines."""
    h, w, _ = rgb.shape
    dist = np.linalg.norm(rgb.astype(np.float32) - bg_rgb, axis=-1)
    fg = (dist > 72.0).astype(np.float32)

    col_energy = fg.sum(axis=0)
    row_energy = fg.sum(axis=1)

    xs = [0]
    margin_x = max(4, int(w / (cols * 4)))
    for c in range(1, cols):
        nom = int(round(w * c / cols))
        lo = max(xs[-1] + 8, nom - margin_x)
        hi = min(w - 8, nom + margin_x)
        if lo >= hi:
            xs.append(nom)
        else:
            window = col_energy[lo : hi + 1]
            min_val = float(window.min())
            candidates = np.where(window <= min_val + 1e-3)[0] + lo
            best = int(np.median(candidates))
            xs.append(best)
    xs.append(w)

    ys = [0]
    margin_y = max(4, int(h / (rows * 4)))
    for r in range(1, rows):
        nom = int(round(h * r / rows))
        lo = max(ys[-1] + 8, nom - margin_y)
        hi = min(h - 8, nom + margin_y)
        if lo >= hi:
            ys.append(nom)
        else:
            window = row_energy[lo : hi + 1]
            min_val = float(window.min())
            candidates = np.where(window <= min_val + 1e-3)[0] + lo
            best = int(np.median(candidates))
            ys.append(best)
    ys.append(h)
    return ys, xs


def extract_cell_rgba(
    cell_rgb: np.ndarray, bg_rgb: np.ndarray, is_bottom_right: bool = False
) -> Image.Image:
    """Chroma-key cell background, despill magenta fringe, and center to 256x256 RGBA."""
    ch, cw, _ = cell_rgb.shape
    f_rgb = cell_rgb.astype(np.float32)
    dist_rgb = np.linalg.norm(f_rgb - bg_rgb, axis=-1)

    lab = cv2.cvtColor(cell_rgb, cv2.COLOR_RGB2Lab).astype(np.float32)
    bg_pixel_img = np.clip(bg_rgb, 0, 255).astype(np.uint8).reshape(1, 1, 3)
    bg_lab = cv2.cvtColor(bg_pixel_img, cv2.COLOR_RGB2Lab).astype(np.float32).reshape(3)
    dist_lab = np.linalg.norm(lab - bg_lab, axis=-1)

    is_magenta_bg = bool(bg_rgb[0] > 180 and bg_rgb[2] > 180 and bg_rgb[1] < 95)
    r_ch, g_ch, b_ch = f_rgb[:, :, 0], f_rgb[:, :, 1], f_rgb[:, :, 2]

    bg_cand = (dist_rgb < 68.0) | (dist_lab < 28.0)
    if is_magenta_bg:
        mag_shadow = (
            (dist_rgb < 155.0)
            & (r_ch > g_ch + 40.0)
            & (b_ch > g_ch + 40.0)
            & (np.abs(r_ch - b_ch) < 42.0)
        )
        bg_cand = bg_cand | mag_shadow
    num_labels, labels = cv2.connectedComponents(bg_cand.astype(np.uint8), connectivity=4)

    border_ids = set(np.unique(labels[0, :]).tolist())
    border_ids.update(np.unique(labels[-1, :]).tolist())
    border_ids.update(np.unique(labels[:, 0]).tolist())
    border_ids.update(np.unique(labels[:, -1]).tolist())
    border_ids.discard(0)

    is_bg = np.isin(labels, list(border_ids)) if border_ids else np.zeros((ch, cw), dtype=bool)

    if is_magenta_bg and num_labels > 1:
        for lid in range(1, num_labels):
            if lid in border_ids:
                continue
            comp = labels == lid
            area = int(comp.sum())
            if area < 8:
                continue
            if (
                float(np.median(r_ch[comp] - g_ch[comp])) > 75.0
                and float(np.median(b_ch[comp] - g_ch[comp])) > 75.0
                and float(np.median(np.abs(r_ch[comp] - b_ch[comp]))) < 42.0
                and float(np.median((r_ch[comp] + b_ch[comp]) * 0.5)) > 125.0
            ):
                is_bg |= comp

    alpha = np.where(is_bg, 0.0, 255.0).astype(np.float32)

    kernel3 = np.ones((3, 3), np.uint8)
    edge_ring = (cv2.dilate(is_bg.astype(np.uint8), kernel3, iterations=2) > 0) & (~is_bg)
    if np.any(edge_ring):
        soft = np.clip((dist_rgb - 40.0) / 52.0, 0.0, 1.0) * 255.0
        alpha[edge_ring] = np.minimum(alpha[edge_ring], soft[edge_ring])

    clean_rgb = f_rgb.copy()
    if is_magenta_bg:
        r_f = clean_rgb[:, :, 0]
        g_f = clean_rgb[:, :, 1]
        b_f = clean_rgb[:, :, 2]
        spill = np.maximum(0.0, np.minimum(r_f - g_f, b_f - g_f))
        fringe = edge_ring | (alpha < 250.0)
        glass_tint = (
            (r_f > g_f + 22.0)
            & (b_f > g_f + 22.0)
            & (np.abs(r_f - b_f) < 42.0)
            & (((r_f + b_f) * 0.5) > 118.0)
        )
        mask_sp = (fringe | glass_tint) & (spill > 0.0)
        clean_rgb[:, :, 0][mask_sp] -= spill[mask_sp] * 0.92
        clean_rgb[:, :, 2][mask_sp] -= spill[mask_sp] * 0.92

    # Remove tiny isolated border specks and optional Gemini bottom-right corner sparkle
    fg_bin = (alpha > 20.0).astype(np.uint8)
    fg_n, fg_labels, fg_stats, _ = cv2.connectedComponentsWithStats(fg_bin, connectivity=8)
    min_speck = max(20, int(ch * cw * 0.0025))
    max_comp_area = max(
        (int(fg_stats[lid, cv2.CC_STAT_AREA]) for lid in range(1, fg_n)),
        default=0,
    )
    br_x = int(cw * 0.84)
    br_y = int(ch * 0.84)
    for lid in range(1, fg_n):
        area = int(fg_stats[lid, cv2.CC_STAT_AREA])
        x = int(fg_stats[lid, cv2.CC_STAT_LEFT])
        y = int(fg_stats[lid, cv2.CC_STAT_TOP])
        is_br_watermark = (
            is_bottom_right
            and x >= br_x
            and y >= br_y
            and area < max(min_speck, int(max_comp_area * 0.05))
        )
        if area < min_speck or is_br_watermark:
            alpha[fg_labels == lid] = 0.0

    ys_nz, xs_nz = np.where(alpha > 15.0)
    if len(ys_nz) == 0:
        return Image.new("RGBA", (CANVAS_SIZE, CANVAS_SIZE), (0, 0, 0, 0))

    y0, y1 = int(ys_nz.min()), int(ys_nz.max()) + 1
    x0, x1 = int(xs_nz.min()), int(xs_nz.max()) + 1

    rgba = np.dstack([np.clip(clean_rgb, 0, 255), np.clip(alpha, 0, 255)]).astype(np.uint8)
    crop = Image.fromarray(rgba[y0:y1, x0:x1], mode="RGBA")
    bw, bh = crop.size
    scale = min(INNER_BOX / max(1, bw), INNER_BOX / max(1, bh))
    nw = max(1, int(round(bw * scale)))
    nh = max(1, int(round(bh * scale)))
    resized = crop.resize((nw, nh), Image.Resampling.LANCZOS)

    canvas = Image.new("RGBA", (CANVAS_SIZE, CANVAS_SIZE), (0, 0, 0, 0))
    canvas.paste(resized, ((CANVAS_SIZE - nw) // 2, (CANVAS_SIZE - nh) // 2), resized)
    return canvas


def build_preview_sheet(
    cells: list[tuple[dict[str, str], Image.Image]], rows: int, cols: int
) -> Image.Image:
    """Render a labeled dark-mode contact sheet for quick visual inspection."""
    tile_w, tile_h = 280, 310
    sheet = Image.new("RGB", (cols * tile_w, rows * tile_h), (26, 26, 30))
    draw = ImageDraw.Draw(sheet)
    font = ImageFont.load_default()
    for idx, (slot, icon) in enumerate(cells):
        r, c = divmod(idx, cols)
        ox, oy = c * tile_w, r * tile_h
        draw.rectangle(
            [ox + 6, oy + 6, ox + tile_w - 6, oy + tile_h - 6],
            outline=(58, 58, 66),
            width=1,
        )
        sheet.paste(icon, (ox + (tile_w - CANVAS_SIZE) // 2, oy + 10), icon)
        label = f"{slot['id']} · {slot['name']}"
        if len(label) > 36:
            label = label[:33] + "..."
        draw.text((ox + 12, oy + 276), label, fill=(235, 235, 240), font=font)
    return sheet


def locate_incoming_image(incoming_dir: Path, sheet_key: str) -> Path | None:
    for ext in SUPPORTED_EXTS:
        cand = incoming_dir / f"{sheet_key}{ext}"
        if cand.is_file():
            return cand
    return None


def process_sheet(
    sheet_entry: dict[str, Any],
    incoming_path: Path,
    sliced_dir: Path,
    preview_dir: Path,
    icon_dir: Path | None = None,
    backup_dir: Path | None = None,
    apply_live: bool = False,
) -> list[Path]:
    rows = int(sheet_entry["rows"])
    cols = int(sheet_entry["cols"])
    slots: list[dict[str, str]] = sheet_entry["slots"]

    with Image.open(incoming_path) as im:
        rgb = np.array(im.convert("RGB"))

    bg_rgb = detect_bg_rgb(rgb)
    y_cuts, x_cuts = find_grid_cuts(rgb, bg_rgb, rows, cols)

    sliced_dir.mkdir(parents=True, exist_ok=True)
    preview_dir.mkdir(parents=True, exist_ok=True)

    rendered: list[tuple[dict[str, str], Image.Image]] = []
    written: list[Path] = []
    for idx, slot in enumerate(slots):
        r, c = divmod(idx, cols)
        cell_rgb = rgb[y_cuts[r] : y_cuts[r + 1], x_cuts[c] : x_cuts[c + 1]]
        icon = extract_cell_rgba(
            cell_rgb,
            bg_rgb,
            is_bottom_right=(r == rows - 1 and c == cols - 1),
        )
        out_preview = sliced_dir / f"{slot['id']}.png"
        icon.save(out_preview, "PNG")
        rendered.append((slot, icon))
        written.append(out_preview)

        if apply_live and icon_dir is not None:
            live_dest = icon_dir / f"{slot['id']}.png"
            if live_dest.is_file() and backup_dir is not None:
                backup_dir.mkdir(parents=True, exist_ok=True)
                bak_dest = backup_dir / live_dest.name
                if not bak_dest.exists():
                    shutil.copy2(live_dest, bak_dest)
            icon.save(live_dest, "PNG")

    contact = build_preview_sheet(rendered, rows, cols)
    contact.save(preview_dir / f"{sheet_entry['key']}_preview.png", "PNG")
    return written


def run_self_test(sheet_dir: Path) -> int:
    ref = sheet_dir / "style_reference.png"
    if not ref.is_file():
        print(f"Missing style reference for self-test: {ref}", file=sys.stderr)
        return 1
    fake_entry = {
        "key": "self_test",
        "rows": 2,
        "cols": 2,
        "slots": [
            {"id": "TEST_0001", "name": "Peanut butter"},
            {"id": "TEST_0002", "name": "Olive oil"},
            {"id": "TEST_0003", "name": "Jar olives"},
            {"id": "TEST_0004", "name": "Dog food"},
        ],
    }
    with tempfile.TemporaryDirectory() as tmp:
        tdir = Path(tmp)
        outs = process_sheet(
            fake_entry,
            ref,
            tdir / "sliced",
            tdir / "preview",
            apply_live=False,
        )
        assert len(outs) == 4, f"Expected 4 outputs, got {len(outs)}"
        for p in outs:
            arr = np.array(Image.open(p).convert("RGBA"))
            assert arr.shape == (CANVAS_SIZE, CANVAS_SIZE, 4), f"Bad shape {arr.shape}"
            corners = [arr[0, 0, 3], arr[0, -1, 3], arr[-1, 0, 3], arr[-1, -1, 3]]
            assert all(c == 0 for c in corners), f"Opaque corner in {p.name}: {corners}"
            fg_ratio = float((arr[:, :, 3] > 200).mean())
            assert 0.15 <= fg_ratio <= 0.85, f"Unexpected fg ratio {fg_ratio:.3f} in {p.name}"
    print("SELF-TEST OK: 4/4 transparent 256x256 RGBA icons verified.")
    return 0


def main(argv: list[str] | None = None) -> int:
    icon_dir, sheet_dir = _default_dirs()
    parser = argparse.ArgumentParser(
        description="Slice Gemini Web grocery icon sheets into 256x256 RGBA icons."
    )
    parser.add_argument(
        "--sheet",
        default="",
        help="Optional single sheet key (e.g. sheet_01). Defaults to all found in incoming/.",
    )
    parser.add_argument(
        "--apply",
        action="store_true",
        help="Copy sliced icons into live grocery-icons/ (backs up prior photos first).",
    )
    parser.add_argument(
        "--self-test",
        action="store_true",
        help="Run end-to-end verification on style_reference.png inside a temp directory.",
    )
    args = parser.parse_args(argv)

    if args.self_test:
        return run_self_test(sheet_dir)

    manifest_path = sheet_dir / "manifest.json"
    if not manifest_path.is_file():
        print(f"Manifest not found: {manifest_path}", file=sys.stderr)
        return 1
    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    incoming_dir = sheet_dir / "incoming"
    sliced_dir = sheet_dir / "sliced"
    preview_dir = sheet_dir / "preview"
    backup_dir = sheet_dir / "backup_photos"

    sheets = manifest.get("sheets") or []
    if args.sheet:
        sheets = [s for s in sheets if s.get("key") == args.sheet]
        if not sheets:
            print(f"Unknown sheet key: {args.sheet}", file=sys.stderr)
            return 1

    processed = 0
    for entry in sheets:
        img_path = locate_incoming_image(incoming_dir, entry["key"])
        if img_path is None:
            continue
        outs = process_sheet(
            entry,
            img_path,
            sliced_dir,
            preview_dir,
            icon_dir=icon_dir,
            backup_dir=backup_dir,
            apply_live=args.apply,
        )
        processed += 1
        mode = "APPLIED LIVE" if args.apply else "PREVIEW ONLY"
        print(
            f"[{mode}] {entry['key']} ({img_path.name}) -> {len(outs)} icons; "
            f"contact sheet: {preview_dir / (entry['key'] + '_preview.png')}"
        )

    if processed == 0:
        print(
            f"No sheet images found in {incoming_dir}. Save downloads as sheet_01.png .. sheet_10.png first."
        )
        return 0
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
