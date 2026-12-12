#!/usr/bin/env python3
"""Export approved Stage-1 slide images as numbered canvas-resolution PNGs and a zip archive."""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import shutil
import sys
from uuid import uuid4
import zipfile
from pathlib import Path
from typing import Any

from PIL import Image

if __package__:
    from ._runtime_utils import configure_utf8_stdio
else:
    from _runtime_utils import configure_utf8_stdio

CANVAS_SIZES: dict[str, tuple[int, int]] = {
    "16:9": (1920, 1080),
    "3:4": (1080, 1440),
    "9:16": (1080, 1920),
    "1:1": (1440, 1440),
}

SLIDE_FILENAME_RE = re.compile(r"^s(\d+)\.(?:png|jpe?g|webp)$", re.IGNORECASE)
NUMBERED_PNG_RE = re.compile(r"^\d{2,}\.png$", re.IGNORECASE)
RATIO_TOLERANCE = 0.01
IMAGES_RECEIPT_SUFFIX = ".yf.json"


def _norm_path_key(path: Path) -> str:
    return os.path.normcase(str(path.resolve()))


def _sha256_file(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def compute_images_input_digest(ratio: str, items: list[tuple[str, str]]) -> str:
    """按画幅、顺序、相对路径与文件内容哈希计算组图输入摘要（供 preview 校验一致性）。"""
    payload = {"ratio": normalize_ratio(ratio), "inputs": [[p, h] for p, h in items]}
    return hashlib.sha256(json.dumps(payload, ensure_ascii=False, separators=(",", ":")).encode("utf-8")).hexdigest()


def _input_label(src: Path, deck_dir: Path | None) -> str:
    resolved = src.resolve()
    if deck_dir is not None:
        try:
            return resolved.relative_to(deck_dir.resolve()).as_posix()
        except ValueError:
            pass
    return resolved.name


def _previous_managed_pngs(target_dir: Path, receipt_path: Path) -> list[Path]:
    """优先仅清理上次本工具在清单中记录的编号图；无有效清单时兼容旧目录按编号正则清理。"""
    if not target_dir.is_dir():
        return []
    if receipt_path.is_file():
        try:
            data = json.loads(receipt_path.read_text(encoding="utf-8"))
            if isinstance(data, dict) and isinstance(data.get("files"), list):
                managed: list[Path] = []
                for name in data["files"]:
                    if isinstance(name, str) and NUMBERED_PNG_RE.match(Path(name).name):
                        cand = target_dir / Path(name).name
                        if cand.is_file():
                            managed.append(cand)
                return managed
        except (OSError, ValueError, TypeError):
            pass
    return [p for p in target_dir.iterdir() if p.is_file() and NUMBERED_PNG_RE.match(p.name)]


def _atomic_replace_and_remove(
    work_root: Path,
    replacements: list[tuple[Path, Path]],
    removals: list[Path],
) -> None:
    """原子替换一组文件并清理旧项；任意一步失败时逆序全量恢复上一版文件。"""
    backup_dir = work_root / f".yf-images-backup-{uuid4().hex}"
    backup_dir.mkdir(parents=True, exist_ok=True)
    backups: dict[Path, Path | None] = {}
    touched: list[Path] = []
    bak_idx = 0

    def _snapshot(dst: Path) -> None:
        nonlocal bak_idx
        if dst in backups:
            return
        if dst.is_file():
            bak_idx += 1
            bak_path = backup_dir / f"bak-{bak_idx}-{dst.name}"
            shutil.copy2(dst, bak_path)
            backups[dst] = bak_path
        else:
            backups[dst] = None

    try:
        for src, dst in replacements:
            dst.parent.mkdir(parents=True, exist_ok=True)
            _snapshot(dst)
            src.replace(dst)
            touched.append(dst)
        for dst in removals:
            if dst.is_file():
                _snapshot(dst)
                dst.unlink()
                touched.append(dst)
    except Exception:
        for dst in reversed(touched):
            bak = backups.get(dst)
            try:
                if bak is not None and bak.is_file():
                    dst.parent.mkdir(parents=True, exist_ok=True)
                    shutil.copy2(bak, dst)
                else:
                    dst.unlink(missing_ok=True)
            except OSError:
                pass
        raise
    finally:
        shutil.rmtree(backup_dir, ignore_errors=True)


def normalize_ratio(raw: str | None) -> str:
    s = (raw or "").strip().lower().replace("：", ":").replace("×", "x")
    if s in ("3:4", "3x4", "1080x1440", "portrait"):
        return "3:4"
    if s in ("9:16", "9x16", "1080x1920", "vertical"):
        return "9:16"
    if s in ("1:1", "1x1", "1440x1440", "square"):
        return "1:1"
    if s in ("16:9", "16x9", "1920x1080", "landscape"):
        return "16:9"
    raise ValueError(f"Unsupported canvas ratio: {raw!r} (expected 16:9, 3:4, 9:16, or 1:1)")


def _infer_ratio_from_size(width: int, height: int) -> str:
    if width <= 0 or height <= 0:
        return "16:9"
    actual = width / float(height)
    best_ratio = "16:9"
    best_err = float("inf")
    for key, (cw, ch) in CANVAS_SIZES.items():
        expected = cw / float(ch)
        err = abs(actual - expected) / expected
        if err < best_err:
            best_err = err
            best_ratio = key
    return best_ratio


def _detect_deck_ratio(deck_dir: Path | None, first_image: Path | None) -> str:
    if deck_dir is not None:
        meta_path = deck_dir / "meta.json"
        if meta_path.is_file():
            try:
                meta = json.loads(meta_path.read_text(encoding="utf-8"))
                if isinstance(meta, dict):
                    raw = meta.get("aspect_ratio") or meta.get("ratio")
                    if isinstance(raw, str) and raw.strip():
                        return normalize_ratio(raw)
            except Exception:
                pass
        html_path = deck_dir / "web" / "index.html"
        if html_path.is_file():
            try:
                head = html_path.read_text(encoding="utf-8", errors="ignore")[:16384]
                m = re.search(r'\bdata-ratio=["\']([^"\']+)["\']', head, re.IGNORECASE)
                if m:
                    return normalize_ratio(m.group(1))
            except Exception:
                pass
    if first_image is not None and first_image.is_file():
        try:
            with Image.open(first_image) as im:
                return _infer_ratio_from_size(*im.size)
        except Exception:
            pass
    return "16:9"


def _collect_slide_images(
    deck_dir: Path | None,
    ref_dir: Path | None,
    inputs: list[Path] | None,
) -> list[Path]:
    if inputs:
        for p in inputs:
            if not p.is_file():
                raise FileNotFoundError(f"Slide image not found: {p}")
        return list(inputs)

    search_dirs: list[Path] = []
    if ref_dir is not None:
        search_dirs.append(ref_dir)
    if deck_dir is not None:
        search_dirs.append(deck_dir / "assets" / "reference")
        search_dirs.append(deck_dir)

    for cand_dir in search_dirs:
        if not cand_dir.is_dir():
            continue
        matched: list[tuple[int, str, Path]] = []
        for entry in cand_dir.iterdir():
            if not entry.is_file():
                continue
            m = SLIDE_FILENAME_RE.match(entry.name)
            if m:
                matched.append((int(m.group(1)), entry.name, entry))
        if matched:
            matched.sort(key=lambda t: (t[0], t[1]))
            return [t[2] for t in matched]

    target_desc = str(ref_dir or deck_dir or ".")
    raise FileNotFoundError(f"No Stage-1 slide images (s1.png .. sN.png) found under {target_desc}")


def export_deck_images(
    deck_dir: Path | str | None = None,
    *,
    ref_dir: Path | str | None = None,
    inputs: list[Path | str] | None = None,
    ratio: str | None = None,
    out_dir: Path | str | None = None,
    out_zip: Path | str | None = None,
    tolerance: float = RATIO_TOLERANCE,
) -> dict[str, Any]:
    """Export approved Stage-1 slides to dist/images/01.png..NN.png and dist/images.zip at canvas size."""
    resolved_deck = Path(deck_dir).resolve() if deck_dir is not None else None
    resolved_ref = Path(ref_dir).resolve() if ref_dir is not None else None
    resolved_inputs = [Path(p).resolve() for p in inputs] if inputs else None

    if resolved_deck is None and resolved_ref is not None:
        if resolved_ref.name == "reference" and resolved_ref.parent.name == "assets":
            resolved_deck = resolved_ref.parent.parent
        else:
            resolved_deck = resolved_ref.parent
    if resolved_deck is None:
        resolved_deck = Path.cwd().resolve()

    slides = _collect_slide_images(resolved_deck, resolved_ref, resolved_inputs)
    norm_ratio = normalize_ratio(ratio) if (ratio and ratio.strip()) else _detect_deck_ratio(resolved_deck, slides[0])
    canvas_w, canvas_h = CANVAS_SIZES[norm_ratio]
    expected_aspect = canvas_w / float(canvas_h)

    target_dir = Path(out_dir).resolve() if out_dir is not None else (resolved_deck / "dist" / "images")
    target_zip = Path(out_zip).resolve() if out_zip is not None else (resolved_deck / "dist" / "images.zip")
    receipt_path = target_zip.with_suffix(IMAGES_RECEIPT_SUFFIX)

    # 1. 先检查所有输入文件存在、比例合法，并计算将被替换/清理的目标集合，拒绝输入输出重合以防误删源图
    inspected: list[tuple[Path, int, int, str]] = []
    for src in slides:
        with Image.open(src) as im:
            w, h = im.size
        if w <= 0 or h <= 0:
            raise ValueError(f"Invalid image dimensions for {src}: {w}x{h}")
        actual_aspect = w / float(h)
        rel_err = abs(actual_aspect - expected_aspect) / expected_aspect
        if rel_err > tolerance:
            raise ValueError(
                f"{src.name} aspect ratio {w}x{h} ({actual_aspect:.4f}) does not match deck ratio "
                f"{norm_ratio} ({canvas_w}x{canvas_h}, {expected_aspect:.4f}; diff {rel_err * 100:.2f}% > {tolerance * 100:.1f}%)"
            )
        inspected.append((src.resolve(), w, h, _sha256_file(src)))

    planned_pngs = [target_dir / f"{idx:02d}.png" for idx in range(1, len(inspected) + 1)]
    prev_managed = _previous_managed_pngs(target_dir, receipt_path)
    planned_keys = {_norm_path_key(p) for p in planned_pngs}
    stale_removals = [p for p in prev_managed if _norm_path_key(p) not in planned_keys]

    danger_keys = planned_keys | {_norm_path_key(p) for p in stale_removals} | {
        _norm_path_key(target_zip),
        _norm_path_key(receipt_path),
    }
    conflicts = [str(src) for src, _, _, _ in inspected if _norm_path_key(src) in danger_keys]
    if conflicts:
        raise ValueError(
            "输出路径与输入源图重合，已中止导出以避免删除或覆盖源图：" + "、".join(conflicts)
        )

    target_dir.mkdir(parents=True, exist_ok=True)
    target_zip.parent.mkdir(parents=True, exist_ok=True)

    # 2. 在暂存区完整生成全部 PNG、ZIP 与输入校验清单
    stage_dir = target_zip.parent / f".yf-images-stage-{uuid4().hex}"
    stage_imgs = stage_dir / "images"
    stage_imgs.mkdir(parents=True, exist_ok=True)

    warnings: list[str] = []
    exported: list[dict[str, Any]] = []
    staged_pngs: list[tuple[str, Path, Path]] = []
    digest_items: list[tuple[str, str]] = []
    manifest_inputs: list[dict[str, str]] = []

    try:
        for idx, (src, w, h, src_sha) in enumerate(inspected, start=1):
            out_name = f"{idx:02d}.png"
            staged_path = stage_imgs / out_name
            final_path = target_dir / out_name
            upscaled = False
            resized = False
            with Image.open(src) as raw:
                im = raw.convert("RGBA") if raw.mode in ("RGBA", "LA") else raw.convert("RGB")
                if w < canvas_w or h < canvas_h:
                    upscaled = True
                    resized = True
                    warn_msg = (
                        f"{src.name}: source size {w}x{h} is below {norm_ratio} canvas size "
                        f"{canvas_w}x{canvas_h}; upscaling with Lanczos."
                    )
                    warnings.append(warn_msg)
                    print(f"[export_images] warning: {warn_msg}", file=sys.stderr)
                    im = im.resize((canvas_w, canvas_h), Image.Resampling.LANCZOS)
                elif (w, h) != (canvas_w, canvas_h):
                    resized = True
                    im = im.resize((canvas_w, canvas_h), Image.Resampling.LANCZOS)
                im.save(staged_path, format="PNG", optimize=True)

            label = _input_label(src, resolved_deck)
            digest_items.append((label, src_sha))
            manifest_inputs.append({"path": label, "sha256": src_sha})
            staged_pngs.append((out_name, staged_path, final_path))
            exported.append(
                {
                    "slide": idx,
                    "name": out_name,
                    "source": str(src),
                    "path": str(final_path),
                    "source_size": [w, h],
                    "size": [canvas_w, canvas_h],
                    "upscaled": upscaled,
                    "resized": resized,
                }
            )

        staged_zip = stage_dir / target_zip.name
        with zipfile.ZipFile(staged_zip, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            for arcname, staged_path, _final in staged_pngs:
                zf.write(staged_path, arcname=arcname)

        zip_sha = _sha256_file(staged_zip)
        input_digest = compute_images_input_digest(norm_ratio, digest_items)
        staged_receipt = stage_dir / receipt_path.name
        receipt_payload = {
            "ratio": norm_ratio,
            "input_digest": input_digest,
            "zip_sha256": zip_sha,
            "files": [arcname for arcname, _, _ in staged_pngs],
            "inputs": manifest_inputs,
        }
        staged_receipt.write_text(json.dumps(receipt_payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

        # 3. 原子替换目标目录与 ZIP，并清理上次遗留的多余编号图；任一步失败全量回滚
        replacements = [(staged_path, final_path) for _, staged_path, final_path in staged_pngs]
        replacements.append((staged_zip, target_zip))
        replacements.append((staged_receipt, receipt_path))
        _atomic_replace_and_remove(target_zip.parent, replacements, stale_removals)
    finally:
        shutil.rmtree(stage_dir, ignore_errors=True)

    return {
        "ok": True,
        "ratio": norm_ratio,
        "canvas": {"width": canvas_w, "height": canvas_h},
        "count": len(exported),
        "out_dir": str(target_dir),
        "zip": str(target_zip),
        "zip_sha256": zip_sha,
        "input_digest": input_digest,
        "receipt": str(receipt_path),
        "images": exported,
        "warnings": warnings,
    }


def main(argv: list[str] | None = None) -> int:
    configure_utf8_stdio()
    parser = argparse.ArgumentParser(
        description="Export Stage-1 slide images to dist/images/01..NN.png at canvas size and dist/images.zip."
    )
    parser.add_argument("deck_pos", nargs="?", default=None, help="Deck folder path (optional positional)")
    parser.add_argument("--deck", "--deck-dir", dest="deck_dir", default=None, help="Deck folder path")
    parser.add_argument("--ref-dir", default=None, help="Override reference images directory")
    parser.add_argument("--inputs", nargs="+", default=None, help="Explicit slide image paths in order")
    parser.add_argument("--ratio", default=None, help="Canvas ratio: 16:9, 3:4, 9:16, or 1:1")
    parser.add_argument("--out-dir", default=None, help="Output directory for numbered PNGs (default: <deck>/dist/images)")
    parser.add_argument("--out-zip", default=None, help="Output zip path (default: <deck>/dist/images.zip)")
    parser.add_argument("--json", action="store_true", help="Print JSON summary")
    args = parser.parse_args(argv)

    deck_arg = args.deck_dir or args.deck_pos
    try:
        res = export_deck_images(
            deck_dir=deck_arg,
            ref_dir=args.ref_dir,
            inputs=args.inputs,
            ratio=args.ratio,
            out_dir=args.out_dir,
            out_zip=args.out_zip,
        )
    except Exception as exc:
        err_payload = {"ok": False, "error": str(exc)}
        if args.json:
            print(json.dumps(err_payload, ensure_ascii=False))
        else:
            print(f"error: {exc}", file=sys.stderr)
        return 1

    print(json.dumps(res, ensure_ascii=False, indent=None if args.json else 2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
