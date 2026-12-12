#!/usr/bin/env python3
"""Export approved Stage-1 slide images as numbered canvas-resolution PNGs and a zip archive."""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import shutil
import stat
import sys
from uuid import uuid4
import zipfile
from pathlib import Path
from typing import Any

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
LEGACY_IMAGES_RECEIPT_SUFFIX = ".yf.json"


def zip_receipt_path(target_zip: Path) -> Path:
    """组图回执采用保留 .zip 的双后缀（如 images.zip.yf.json），避免与同名 images.pptx 互覆。"""
    return target_zip.with_name(f"{target_zip.name}{IMAGES_RECEIPT_SUFFIX}")


def load_zip_receipt(target_zip: Path) -> tuple[dict[str, Any] | None, Path | None]:
    """读取组图回执：优先读取 images.zip.yf.json，并按 zip_sha256 特征兼容读取旧版 .yf.json。"""
    candidates = [zip_receipt_path(target_zip)]
    legacy = target_zip.with_suffix(LEGACY_IMAGES_RECEIPT_SUFFIX)
    if legacy != candidates[0]:
        candidates.append(legacy)
    for cand in candidates:
        if not cand.is_file():
            continue
        try:
            data = json.loads(cand.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            continue
        if isinstance(data, dict) and isinstance(data.get("zip_sha256"), str):
            return data, cand
    return None, None


def _norm_path_key(path: Path) -> str:
    return os.path.normcase(str(path.resolve()))


def _sha256_file(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def compute_images_input_digest(ratio: str, items: list[tuple[str, str]]) -> str:
    """按画幅、顺序、相对路径与文件内容哈希计算组图输入摘要（纯标准库，供 preview 校验一致性）。"""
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


def _index_numbered_images(directory: Path) -> dict[int, list[Path]]:
    """按 SLIDE_FILENAME_RE 解析目录内编号参考图并按数字页号分桶（统一兼容 s1 与 s01）。"""
    buckets: dict[int, list[Path]] = {}
    if not directory.is_dir():
        return buckets
    for entry in directory.iterdir():
        if not entry.is_file():
            continue
        m = SLIDE_FILENAME_RE.match(entry.name)
        if m:
            num = int(m.group(1))
            buckets.setdefault(num, []).append(entry.resolve())
    for num in buckets:
        buckets[num].sort(key=lambda p: p.name.lower())
    return buckets


def inspect_deck_reference_images(
    deck_dir: Path | None,
    meta: dict[str, Any] | None = None,
    ref_dir: Path | None = None,
) -> dict[str, Any]:
    """三端（预览/导出/下载校验）共用的有序参考图结构化解析器（纯标准库，零 Pillow 依赖）。

    规则：
    1. 未显式指定 ref_dir 且存在 yf-deck.json slides 清单时，逐页 1..N 保留页位：
       - 若 slides[].reference 显式声明路径，仅校验该路径，缺失直接标 missing（绝不回退偷用旧编号图）；
       - 未显式声明时，按数字页号索引统一匹配 s1/s01 等编号；同页号多文件标 ambiguous；
    2. 显式指定 ref_dir 或无 slides 清单时，按目录数字页号索引解析并拦截同号歧义。
    """
    resolved_deck = deck_dir.resolve() if deck_dir is not None else None
    loaded_meta = meta
    if ref_dir is None and loaded_meta is None and resolved_deck is not None:
        meta_file = resolved_deck / "yf-deck.json"
        if meta_file.is_file():
            try:
                raw = json.loads(meta_file.read_text(encoding="utf-8-sig"))
                if isinstance(raw, dict):
                    loaded_meta = raw
            except (OSError, ValueError):
                loaded_meta = None

    if ref_dir is None and resolved_deck is not None and isinstance(loaded_meta, dict) and isinstance(loaded_meta.get("slides"), list) and loaded_meta["slides"]:
        index_map = _index_numbered_images(resolved_deck / "assets" / "reference")
        slots: list[dict[str, Any]] = []
        for idx, item in enumerate(loaded_meta["slides"], start=1):
            raw_ref = item.get("reference") if isinstance(item, dict) else None
            if isinstance(raw_ref, str) and raw_ref.strip():
                cand = (resolved_deck / raw_ref.strip()).resolve()
                if cand.is_file() and cand.is_relative_to(resolved_deck):
                    slots.append({"page": idx, "path": cand, "source": "explicit", "error": None})
                else:
                    slots.append({
                        "page": idx,
                        "path": None,
                        "source": "missing",
                        "error": f"第 {idx} 页显式参考图缺失或越界：{raw_ref.strip()}",
                    })
            else:
                cands = index_map.get(idx, [])
                if len(cands) == 1:
                    slots.append({"page": idx, "path": cands[0], "source": "indexed", "error": None})
                elif len(cands) > 1:
                    names = "、".join(p.name for p in cands)
                    slots.append({
                        "page": idx,
                        "path": None,
                        "source": "ambiguous",
                        "error": f"第 {idx} 页存在多个同号参考图（{names}），请消除歧义",
                    })
                else:
                    slots.append({
                        "page": idx,
                        "path": None,
                        "source": "missing",
                        "error": f"第 {idx} 页缺少参考图（未找到 s{idx}/s{idx:02d}）",
                    })
        issues = [s["error"] for s in slots if s["error"]]
        paths = [s["path"] for s in slots if s["path"] is not None]
        has_reference_intent = any(
            s["source"] in ("explicit", "indexed", "ambiguous")
            or (isinstance(s["error"], str) and "显式参考图" in s["error"])
            for s in slots
        )
        return {
            "mode": "manifest",
            "expected_count": len(slots),
            "slots": slots,
            "paths": paths,
            "any_found": bool(paths),
            "has_reference_intent": has_reference_intent,
            "complete": bool(slots) and not issues,
            "issues": issues,
        }

    search_dirs: list[Path] = []
    if ref_dir is not None:
        search_dirs.append(ref_dir.resolve())
    if resolved_deck is not None:
        search_dirs.append((resolved_deck / "assets" / "reference").resolve())
        search_dirs.append(resolved_deck)

    for cand_dir in search_dirs:
        buckets = _index_numbered_images(cand_dir)
        if not buckets:
            continue
        slots = []
        for num in sorted(buckets):
            cands = buckets[num]
            if len(cands) == 1:
                slots.append({"page": num, "path": cands[0], "source": "indexed", "error": None})
            else:
                names = "、".join(p.name for p in cands)
                slots.append({
                    "page": num,
                    "path": None,
                    "source": "ambiguous",
                    "error": f"第 {num} 页存在多个同号参考图（{names}），请消除歧义",
                })
        issues = [s["error"] for s in slots if s["error"]]
        paths = [s["path"] for s in slots if s["path"] is not None]
        return {
            "mode": "directory",
            "expected_count": len(slots),
            "slots": slots,
            "paths": paths,
            "any_found": bool(paths),
            "has_reference_intent": bool(slots),
            "complete": bool(slots) and not issues,
            "issues": issues,
        }

    return {
        "mode": "directory",
        "expected_count": 0,
        "slots": [],
        "paths": [],
        "any_found": False,
        "has_reference_intent": False,
        "complete": False,
        "issues": ["未找到任何参考图"],
    }


def resolve_deck_reference_images(
    deck_dir: Path | None,
    meta: dict[str, Any] | None = None,
    ref_dir: Path | None = None,
) -> list[Path]:
    """兼容包装：仅当整稿参考图完整无歧义时返回有序路径列表，缺页或歧义时不返回残缺列表。"""
    info = inspect_deck_reference_images(deck_dir, meta=meta, ref_dir=ref_dir)
    return list(info["paths"]) if info["complete"] else []


def _managed_output_hashes(target_dir: Path, target_zip: Path) -> dict[str, str]:
    """读取上次同目录导出清单中记录的受管输出文件哈希映射（换目录或无清单返回空字典）。"""
    if not target_dir.is_dir():
        return {}
    receipt, _ = load_zip_receipt(target_zip)
    if receipt is None:
        return {}
    prev_out_dir = receipt.get("out_dir")
    if not isinstance(prev_out_dir, str) or not prev_out_dir.strip():
        return {}
    if _norm_path_key(Path(prev_out_dir)) != _norm_path_key(target_dir):
        return {}
    outputs = receipt.get("outputs")
    if not isinstance(outputs, list):
        return {}
    mapping: dict[str, str] = {}
    for item in outputs:
        if not isinstance(item, dict):
            continue
        raw_name = item.get("name")
        expected_sha = item.get("sha256")
        if not isinstance(raw_name, str) or not isinstance(expected_sha, str):
            continue
        safe_name = Path(raw_name).name
        if not NUMBERED_PNG_RE.match(safe_name):
            continue
        mapping[_norm_path_key(target_dir / safe_name)] = expected_sha
    return mapping


def _find_protected_overwrite_conflicts(
    target_dir: Path,
    target_zip: Path,
    planned_pngs: list[Path],
) -> list[Path]:
    """写入前校验所有即将写入的同名目标：凡无法证明来自同目录上次导出且未手工修改的文件，拒绝静默覆盖。"""
    if not target_dir.is_dir():
        return []
    managed_hashes = _managed_output_hashes(target_dir, target_zip)
    conflicts: list[Path] = []
    for dst in planned_pngs:
        if not dst.is_file():
            continue
        expected_sha = managed_hashes.get(_norm_path_key(dst))
        if expected_sha is None or _sha256_file(dst) != expected_sha:
            conflicts.append(dst)
    return conflicts


def _previous_managed_pngs(
    target_dir: Path,
    target_zip: Path,
    planned_keys: set[str],
) -> tuple[list[Path], list[Path]]:
    """严格四重锁清理旧产物：返回 (可安全清理的旧产物列表, 因手工修改而被保留的旧文件列表)。

    绝不盲删无清单目录中的任何文件；目录变更时绝不删新目录文件；文件哈希变化时保留并告知。
    """
    if not target_dir.is_dir():
        return [], []
    managed_hashes = _managed_output_hashes(target_dir, target_zip)
    if not managed_hashes:
        return [], []

    removable: list[Path] = []
    preserved: list[Path] = []
    receipt, _ = load_zip_receipt(target_zip)
    for item in (receipt or {}).get("outputs") or []:
        if not isinstance(item, dict):
            continue
        raw_name = item.get("name")
        if not isinstance(raw_name, str):
            continue
        safe_name = Path(raw_name).name
        if not NUMBERED_PNG_RE.match(safe_name):
            continue
        cand = (target_dir / safe_name).resolve()
        key = _norm_path_key(cand)
        if key in planned_keys or not cand.is_file():
            continue
        expected_sha = managed_hashes.get(key)
        if expected_sha is not None and _sha256_file(cand) == expected_sha:
            removable.append(cand)
        else:
            preserved.append(cand)
    return removable, preserved


def _rmtree_safe(path: Path) -> None:
    """Windows 下 shutil.copy2 会继承只读属性，删除临时备份目录前先解除只读位。"""
    def _clear_readonly(func, p, _exc):
        try:
            os.chmod(p, stat.S_IWRITE | stat.S_IREAD)
            func(p)
        except OSError:
            pass

    if sys.version_info >= (3, 12):
        shutil.rmtree(path, onexc=_clear_readonly)
    else:
        shutil.rmtree(path, onerror=_clear_readonly)


def _atomic_replace_and_remove(
    work_root: Path,
    replacements: list[tuple[Path, Path]],
    removals: list[Path],
) -> None:
    """原子替换一组文件并清理旧项；回滚失败时保留备份目录与恢复映射清单并报出完整故障信息。"""
    backup_dir = work_root / f".yf-images-backup-{uuid4().hex}"
    backup_dir.mkdir(parents=True, exist_ok=True)
    backups: dict[Path, Path | None] = {}
    touched: list[Path] = []
    bak_idx = 0
    keep_backup = False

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
    except Exception as primary_exc:
        rollback_errors: list[str] = []
        for dst in reversed(touched):
            bak = backups.get(dst)
            try:
                if bak is not None and bak.is_file():
                    dst.parent.mkdir(parents=True, exist_ok=True)
                    shutil.copy2(bak, dst)
                else:
                    dst.unlink(missing_ok=True)
            except OSError as rb_exc:
                rollback_errors.append(f"{dst} ({rb_exc})")
        if rollback_errors:
            keep_backup = True
            try:
                manifest = {
                    "primary_error": str(primary_exc),
                    "rollback_errors": rollback_errors,
                    "backups": [
                        {"target": str(d), "backup": str(b) if b is not None else None}
                        for d, b in backups.items()
                    ],
                }
                (backup_dir / "recovery-manifest.json").write_text(
                    json.dumps(manifest, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
                )
            except OSError:
                pass
            raise RuntimeError(
                f"提交失败（{primary_exc}），且部分文件回滚失败（{'; '.join(rollback_errors)}）；"
                f"原始备份已完整保留于：{backup_dir}"
            ) from primary_exc
        raise
    finally:
        if not keep_backup and backup_dir.exists():
            _rmtree_safe(backup_dir)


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
            from PIL import Image

            with Image.open(first_image) as im:
                return _infer_ratio_from_size(*im.size)
        except Exception:
            pass
    return "16:9"


def _collect_slide_images(
    deck_dir: Path | None,
    ref_dir: Path | None,
    inputs: list[Path] | None,
) -> tuple[list[Path], str]:
    """收集并校验参考图：返回 (有序图片列表, scope['explicit-inputs' | 'full-deck'])。缺页或歧义立即报错中止。"""
    if inputs:
        for p in inputs:
            if not p.is_file():
                raise FileNotFoundError(f"Slide image not found: {p}")
        return list(inputs), "explicit-inputs"

    info = inspect_deck_reference_images(deck_dir, ref_dir=ref_dir)
    if info["complete"]:
        return list(info["paths"]), "full-deck"
    if info["mode"] == "manifest" and not info["has_reference_intent"]:
        target_desc = str(ref_dir or deck_dir or ".")
        raise FileNotFoundError(f"No Stage-1 slide images (s1.png .. sN.png) found under {target_desc}")
    if info["issues"]:
        raise ValueError("参考图清单不完整或存在编号歧义，已中止导出并保留原有成品：" + "；".join(info["issues"]))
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

    slides, export_scope = _collect_slide_images(resolved_deck, resolved_ref, resolved_inputs)
    norm_ratio = normalize_ratio(ratio) if (ratio and ratio.strip()) else _detect_deck_ratio(resolved_deck, slides[0])
    canvas_w, canvas_h = CANVAS_SIZES[norm_ratio]
    expected_aspect = canvas_w / float(canvas_h)

    from PIL import Image

    target_dir = Path(out_dir).resolve() if out_dir is not None else (resolved_deck / "dist" / "images")
    target_zip = Path(out_zip).resolve() if out_zip is not None else (resolved_deck / "dist" / "images.zip")
    receipt_path = zip_receipt_path(target_zip)

    # 1. 先检查所有输入文件存在、比例合法，并核对输入重合与受保护同名手工文件，任一冲突均在写入前中止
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
    planned_keys = {_norm_path_key(p) for p in planned_pngs}
    stale_removals, preserved_modified = _previous_managed_pngs(target_dir, target_zip, planned_keys)

    danger_keys = planned_keys | {_norm_path_key(p) for p in stale_removals} | {
        _norm_path_key(target_zip),
        _norm_path_key(receipt_path),
    }
    conflicts = [str(src) for src, _, _, _ in inspected if _norm_path_key(src) in danger_keys]
    if conflicts:
        raise ValueError(
            "输出路径与输入源图重合，已中止导出以避免删除或覆盖源图：" + "、".join(conflicts)
        )

    protected_overwrites = _find_protected_overwrite_conflicts(target_dir, target_zip, planned_pngs)
    if protected_overwrites:
        raise ValueError(
            "输出目录存在非本工具上次导出或已手工修改的同名图片，已中止导出以防静默覆盖（请先另存或改用新输出目录）："
            + "、".join(str(p) for p in protected_overwrites)
        )

    target_dir.mkdir(parents=True, exist_ok=True)
    target_zip.parent.mkdir(parents=True, exist_ok=True)

    # 2. 在暂存区完整生成全部 PNG、ZIP 与输入校验清单
    stage_dir = target_zip.parent / f".yf-images-stage-{uuid4().hex}"
    stage_imgs = stage_dir / "images"
    stage_imgs.mkdir(parents=True, exist_ok=True)

    warnings: list[str] = []
    if preserved_modified:
        preserved_names = "、".join(p.name for p in preserved_modified)
        msg = f"检测到旧编号图已手工修改，已保留不自动清理：{preserved_names}"
        warnings.append(msg)
        print(f"[export_images] warning: {msg}", file=sys.stderr)
    exported: list[dict[str, Any]] = []
    staged_pngs: list[tuple[str, Path, Path, str]] = []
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

            out_sha = _sha256_file(staged_path)
            label = _input_label(src, resolved_deck)
            digest_items.append((label, src_sha))
            manifest_inputs.append({"path": label, "sha256": src_sha})
            staged_pngs.append((out_name, staged_path, final_path, out_sha))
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
            for arcname, staged_path, _final, _osha in staged_pngs:
                zf.write(staged_path, arcname=arcname)

        zip_sha = _sha256_file(staged_zip)
        input_digest = compute_images_input_digest(norm_ratio, digest_items)
        staged_receipt = stage_dir / receipt_path.name
        receipt_payload = {
            "type": "yf-images",
            "scope": export_scope,
            "out_dir": str(target_dir),
            "ratio": norm_ratio,
            "input_digest": input_digest,
            "zip_sha256": zip_sha,
            "files": [arcname for arcname, _, _, _ in staged_pngs],
            "outputs": [{"name": arcname, "sha256": osha} for arcname, _, _, osha in staged_pngs],
            "inputs": manifest_inputs,
        }
        staged_receipt.write_text(json.dumps(receipt_payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

        # 3. 原子替换目标目录与 ZIP，并仅清理同目录且未手工修改的旧受管图；任一步失败全量回滚
        replacements = [(staged_path, final_path) for _, staged_path, final_path, _ in staged_pngs]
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
        "preserved_files": [str(p) for p in preserved_modified],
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
