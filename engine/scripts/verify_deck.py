#!/usr/bin/env python3
"""Visual and structural verification for generated HTML decks and native PPTX files.

Captures headless Chrome/Chromium screenshots of `?slide=1..N`, runs a
programmatic python-pptx structural audit, renders PPTX slides via LibreOffice
(or macOS Keynote PDF export + pdftoppm), and stitches side-by-side comparison sheets.
"""
from __future__ import annotations

import argparse
import contextlib
import functools
import hashlib
import html
import http.server
from io import BytesIO
import json
import math
import os
import re
import shutil
import socketserver
import statistics
import subprocess
import sys
import tempfile
import threading
import time
from pathlib import Path
from typing import Any

from PIL import Image, ImageChops, ImageStat

_SCRIPTS_DIR = Path(__file__).resolve().parent
if str(_SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS_DIR))
import crop_asset as ca
import measure_slide_layout as msl


def _load_sibling_module(module_stem: str) -> Any | None:
    cand_res = (Path(__file__).resolve().parent / f"{module_stem}.py").resolve()
    private_name = f"_oil_slide_{module_stem.lstrip('_')}"
    for mod_name in (private_name, module_stem):
        mod = sys.modules.get(mod_name)
        mod_file = getattr(mod, "__file__", None) if mod is not None else None
        if mod_file:
            try:
                if Path(mod_file).resolve() == cand_res:
                    return mod
            except OSError:
                pass
    if not os.path.isfile(cand_res):
        return None
    try:
        import importlib.util

        spec = importlib.util.spec_from_file_location(private_name, cand_res)
        if spec is None or spec.loader is None:
            return None
        mod = importlib.util.module_from_spec(spec)
        sys.modules[private_name] = mod
        spec.loader.exec_module(mod)
        return mod
    except Exception:
        return None


def _load_runtime_utils() -> Any | None:
    return _load_sibling_module("_runtime_utils")


def _configure_utf8_stdio() -> None:
    ru = _load_runtime_utils()
    if ru is not None:
        ru.configure_utf8_stdio()
        return
    for stream in (sys.stdout, sys.stderr):
        if stream is not None:
            try:
                if not stream.isatty() and hasattr(stream, "reconfigure"):
                    stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass


def _launch_chromium(
    playwright_obj: Any,
    *,
    headless: bool = True,
    args: list[str] | None = None,
    executable_path: str | None = None,
    discover_system: bool = False,
) -> Any:
    ru = _load_runtime_utils()
    if ru is not None:
        return ru.launch_chromium(
            playwright_obj,
            headless=headless,
            args=args,
            executable_path=executable_path,
            discover_system=discover_system,
        )
    launch_kwargs: dict[str, Any] = {"headless": headless}
    if args is not None:
        launch_kwargs["args"] = list(args)
    if executable_path:
        launch_kwargs["executable_path"] = executable_path
    return playwright_obj.chromium.launch(**launch_kwargs)


def find_chrome_binary(explicit: str | None = None) -> str | None:
    ru = _load_runtime_utils()
    if ru is not None:
        return ru.find_chrome_binary(explicit)
    if explicit and Path(explicit).is_file():
        return explicit
    env_bin = os.environ.get("CHROME_BIN") or os.environ.get("CHROMIUM_BIN")
    if env_bin and Path(env_bin).is_file():
        return env_bin

    for cmd in ("google-chrome", "chromium", "chromium-browser", "chrome", "msedge"):
        found = shutil.which(cmd)
        if found:
            return found

    candidates = [
        "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
        "/Applications/Chromium.app/Contents/MacOS/Chromium",
        "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
        "/usr/bin/google-chrome",
        "/usr/bin/chromium",
        "/usr/bin/chromium-browser",
        "C:/Program Files/Google/Chrome/Application/chrome.exe",
        "C:/Program Files (x86)/Google/Chrome/Application/chrome.exe",
    ]
    for path in candidates:
        if Path(path).is_file():
            return path
    return None


class _QuietHandler(http.server.SimpleHTTPRequestHandler):
    def do_GET(self) -> None:
        if self.path.split("?", 1)[0] == "/favicon.ico":
            self.send_response(204)
            self.end_headers()
            return
        super().do_GET()

    def log_message(self, format: str, *args: Any) -> None:
        pass


class _ThreadingStaticServer(socketserver.ThreadingTCPServer):
    allow_reuse_address = True
    daemon_threads = True
    request_queue_size = 64


def _start_static_server(root: Path) -> tuple[socketserver.TCPServer, int]:
    handler = functools.partial(_QuietHandler, directory=str(root))
    server = _ThreadingStaticServer(("127.0.0.1", 0), handler)
    port = int(server.server_address[1])
    # 缩短临时服务的退出等待，不改变网页加载或动画等待时间。
    thread = threading.Thread(target=server.serve_forever, kwargs={"poll_interval": 0.02}, daemon=True)
    thread.start()
    return server, port


def _infer_serve_root(html_path: Path, spec_path: Path | None) -> tuple[Path, str]:
    html_abs = html_path.resolve()
    candidates = [html_abs.parent]
    if html_abs.parent.parent != html_abs.parent:
        candidates.append(html_abs.parent.parent)
    if spec_path:
        spec_abs = spec_path.resolve()
        try:
            common = Path(os.path.commonpath([str(html_abs.parent), str(spec_abs.parent)]))
            candidates.append(common)
        except ValueError:
            pass
    # Prefer the ancestor containing both html and assets/ or spec/
    root = html_abs.parent
    for cand in candidates:
        if (cand / "assets").is_dir() or (cand / "spec").is_dir():
            root = cand
            break
    rel_url = html_abs.relative_to(root).as_posix()
    return root, rel_url


def _detect_verify_canvas_size(
    *,
    spec_path: Path | None = None,
    html_path: Path | None = None,
    ref_paths: list[Path | None] | None = None,
    pptx_path: Path | None = None,
    ratio: str | None = None,
    width: int | None = None,
    height: int | None = None,
) -> tuple[int, int]:
    if width is not None and height is not None and int(width) > 0 and int(height) > 0:
        return int(width), int(height)
    if ratio:
        cw, ch, _ = msl.resolve_measure_canvas(1920, 1080, ratio=ratio)
        return cw, ch
    if spec_path and spec_path.is_file():
        try:
            spec = json.loads(spec_path.read_text(encoding="utf-8"))
            if isinstance(spec, dict):
                c = spec.get("canvas")
                if isinstance(c, dict) and c.get("width") and c.get("height"):
                    return int(c["width"]), int(c["height"])
                r_tok = spec.get("ratio") or spec.get("aspect_ratio") or (c.get("ratio") if isinstance(c, dict) else None)
                if r_tok:
                    cw, ch, _ = msl.resolve_measure_canvas(1920, 1080, ratio=str(r_tok))
                    return cw, ch
        except Exception:
            pass
    if html_path and html_path.is_file():
        try:
            txt = html_path.read_text(encoding="utf-8", errors="ignore")
            m_data = re.search(r'\bdata-canvas\s*=\s*["\'](\d+)x(\d+)["\']', txt, re.I)
            if m_data:
                return int(m_data.group(1)), int(m_data.group(2))
            m_ratio = re.search(r'\bdata-ratio\s*=\s*["\']([^"\']+)["\']', txt, re.I)
            if m_ratio:
                cw, ch, _ = msl.resolve_measure_canvas(1920, 1080, ratio=m_ratio.group(1))
                return cw, ch
            m_page = re.search(r"@page\s*\{\s*size\s*:\s*(\d+)px\s+(\d+)px", txt, re.I)
            if m_page:
                return int(m_page.group(1)), int(m_page.group(2))
            m_stage = re.search(
                r"\.(?:deck-stage|slide)\s*\{[^}]*?\bwidth\s*:\s*(\d+)px\s*;[^}]*?\bheight\s*:\s*(\d+)px",
                txt,
                re.I | re.S,
            )
            if m_stage:
                return int(m_stage.group(1)), int(m_stage.group(2))
        except Exception:
            pass
    if ref_paths:
        for rp in ref_paths:
            if rp and rp.is_file():
                try:
                    with Image.open(rp) as im:
                        cw, ch, _ = msl.resolve_measure_canvas(im.width, im.height)
                        return cw, ch
                except Exception:
                    pass
    if pptx_path and pptx_path.is_file():
        try:
            from pptx import Presentation

            prs = Presentation(str(pptx_path))
            cw, ch, _ = msl.resolve_measure_canvas(int(prs.slide_width), int(prs.slide_height))
            return cw, ch
        except Exception:
            pass
    return 1920, 1080


_BLOCKED_EXTERNAL_FONT_HOSTS = (
    "fonts.googleapis.com",
    "fonts.gstatic.com",
    "use.typekit.net",
    "p.typekit.net",
    "fonts.bunny.net",
    "fast.fonts.net",
    "fonts.loli.net",
    "fonts.font.im",
    "fonts.cat.net",
)


def _attach_local_font_route_guard(context: Any) -> None:
    """Abort slow/blocked external webfont requests during headless capture; local CJK/Latin fonts are bundled."""
    def _route_handler(route: Any) -> None:
        req = route.request
        req_url = str(getattr(req, "url", "") or "").lower()
        is_local = req_url.startswith(
            ("http://127.0.0.1", "http://localhost", "data:", "blob:", "file:")
        )
        res_type = str(getattr(req, "resource_type", "") or "").lower()
        if not is_local and (
            res_type == "font"
            or any(host in req_url for host in _BLOCKED_EXTERNAL_FONT_HOSTS)
        ):
            route.abort("blockedbyclient")
            return
        route.continue_()

    try:
        context.route("**/*", _route_handler)
    except Exception:
        pass


from _verify_contrast import (  # noqa: E402
    _rgb_strip_stats,
    _srgb_channel_to_linear,
    _suggest_region_direction,
    _wcag_contrast_ratio,
    _wcag_contrast_rgb,
    analyze_region_background_risks,
    evaluate_rendered_text_contrast,
    evaluate_text_card_containment,
)
from _verify_pptx_audit import (  # noqa: E402
    _rgb_hex,
    audit_pptx,
    check_html_pptx_image_parity,
    find_soffice,
    render_pptx_to_pngs as _render_pptx_to_pngs_impl,
)


def render_pptx_to_pngs(
    pptx_path: Path,
    out_dir: Path,
    *,
    include_hidden: bool = False,
    use_mupdf: bool = False,
    render_backend: str = "libreoffice",
) -> dict[str, Any]:
    """透传本模块可被单测覆盖的 find_soffice 与 sys.platform。"""
    return _render_pptx_to_pngs_impl(
        pptx_path,
        out_dir,
        include_hidden=include_hidden,
        use_mupdf=use_mupdf,
        render_backend=render_backend,
        _find_soffice=find_soffice,
        _platform=sys.platform,
    )
from _verify_fidelity import (  # noqa: E402
    BG_DELTA_E_THRESHOLD,
    BG_TEXTURE_HTML_FLAT_MAX,
    BG_TEXTURE_RATIO_MIN,
    BG_TEXTURE_REF_MIN,
    EXTRA_TEXT_RATIO_MAX,
    HEADLINE_HEIGHT_RATIO_MIN,
    HEADLINE_INK_WEIGHT_RATIO_MIN,
    _HEADLINE_WINDOWS,
    _compare_slide_backgrounds,
    _get_zone_bg_and_masks,
    _load_font,
    _measure_window_headline,
    _native_headline_ink_density,
    _norm_visible_text,
    _pick_best_headline_pair,
    _rgb_to_lab,
    _split_merged_bands,
    delta_e_cie76,
    evaluate_deck_fidelity,
    evaluate_slide_fidelity,
    extract_html_slide_text_segments,
    extract_prompt_text_lines,
    find_prompt_file,
    find_reference_images,
    mean_pixel_diff_pct,
    stitch_side_by_side,
)

def _safe_page_screenshot(page: Any, out_path: Path, *, timeout_ms: int = 15000) -> None:
    """Capture viewport screenshot with animations disabled and CDP fallback if Playwright font-wait times out."""
    try:
        try:
            page.screenshot(path=str(out_path), full_page=False, animations="disabled", timeout=timeout_ms)
        except TypeError:
            page.screenshot(path=str(out_path), full_page=False)
        return
    except Exception as exc:
        if "timeout" not in str(exc).lower() and "timeout" not in type(exc).__name__.lower():
            raise
    # Fallback: CDP Page.captureScreenshot grabs the rendered frame directly without blocking on hung webfont promises.
    import base64

    cdp = page.context.new_cdp_session(page)
    try:
        cdp_params: dict[str, Any] = {"format": "png", "fromSurface": True}
        vp = getattr(page, "viewport_size", None)
        if isinstance(vp, dict) and vp.get("width") and vp.get("height"):
            cdp_params["clip"] = {
                "x": 0,
                "y": 0,
                "width": int(vp["width"]),
                "height": int(vp["height"]),
                "scale": 1,
            }
        res = cdp.send("Page.captureScreenshot", cdp_params)
        data_b64 = res.get("data") if isinstance(res, dict) else None
        if not data_b64:
            raise RuntimeError("CDP Page.captureScreenshot returned empty data")
        out_path.write_bytes(base64.b64decode(data_b64))
    finally:
        try:
            cdp.detach()
        except Exception:
            pass


def capture_html_slides(
    html_path: Path,
    slide_count: int,
    out_dir: Path,
    width: int = 1920,
    height: int = 1080,
    spec_path: Path | None = None,
    target_slides: list[int] | None = None,
    browser: Any | None = None,
) -> dict[str, Any]:
    if width == 1920 and height == 1080:
        width, height = _detect_verify_canvas_size(spec_path=spec_path, html_path=html_path)
    try:
        from playwright.sync_api import sync_playwright
    except ImportError as exc:
        raise RuntimeError(
            "playwright is required for HTML capture. Install with: pip install playwright"
        ) from exc

    if not html_path.is_file():
        raise FileNotFoundError(f"HTML file not found: {html_path}")

    if target_slides:
        capture_indices = sorted({int(i) for i in target_slides if 1 <= int(i) <= slide_count})
        if not capture_indices:
            capture_indices = list(range(1, slide_count + 1))
    else:
        capture_indices = list(range(1, slide_count + 1))

    out_dir.mkdir(parents=True, exist_ok=True)
    serve_root, rel_url = _infer_serve_root(html_path, spec_path)
    chrome_bin = find_chrome_binary()

    server, port = _start_static_server(serve_root)
    results: list[dict[str, Any]] = []
    owns_browser = browser is None
    pw_ctx = sync_playwright() if owns_browser else contextlib.nullcontext(None)
    try:
        with pw_ctx as p:
            if owns_browser:
                browser = _launch_chromium(
                    p,
                    headless=True,
                    args=[
                        "--no-sandbox",
                        "--disable-gpu-sandbox",
                        "--disable-dev-shm-usage",
                        "--headless=new",
                        "--hide-scrollbars",
                    ],
                    executable_path=chrome_bin,
                    discover_system=False,
                )
            context = browser.new_context(
                viewport={"width": width, "height": height},
                device_scale_factor=1,
            )
            context.set_default_timeout(20000)
            _attach_local_font_route_guard(context)
            page = context.new_page()
            loaded_once = False
            can_fast_switch = False
            bg_audit_stats: dict[str, Any] = {"extra_renders": 0, "extra_ms": 0.0, "pages_sampled": []}

            for idx in capture_indices:
                console_errors: list[str] = []
                page_errors: list[str] = []
                failed_requests: list[str] = []

                def on_console(msg: Any) -> None:
                    if msg.type == "error":
                        txt = msg.text
                        # Ignore default favicon 404 from python http.server
                        if "favicon.ico" not in txt:
                            console_errors.append(txt)

                def on_pageerror(err: Any) -> None:
                    page_errors.append(str(err))

                def on_req_failed(req: Any) -> None:
                    if "favicon.ico" not in req.url:
                        failed_requests.append(f"{req.url} ({req.failure})")

                page.on("console", on_console)
                page.on("pageerror", on_pageerror)
                page.on("requestfailed", on_req_failed)

                switched = False
                if loaded_once and can_fast_switch:
                    try:
                        switched = bool(
                            page.evaluate(
                                """(targetIdx) => {
                                    if (window.__OIL_DECK__ && typeof window.__OIL_DECK__.goTo === 'function') {
                                        window.__OIL_DECK__.goTo(targetIdx - 1, { instant: true });
                                        return true;
                                    }
                                    return false;
                                }""",
                                idx,
                            )
                        )
                    except Exception:
                        switched = False

                if not switched:
                    url = f"http://127.0.0.1:{port}/{rel_url}?slide={idx}"
                    page.goto(url, wait_until="domcontentloaded", timeout=20000)
                    loaded_once = True
                    try:
                        can_fast_switch = bool(
                            page.evaluate("() => !!(window.__OIL_DECK__ && typeof window.__OIL_DECK__.goTo === 'function')")
                        )
                    except Exception:
                        can_fast_switch = False

                page.evaluate(
                    """async (targetIdx) => {
                        if (document.fonts && document.fonts.ready) {
                            await Promise.race([document.fonts.ready, new Promise(r => setTimeout(r, 2500))]);
                        }
                        const activeSlide =
                            document.querySelector(`.slide[data-slide="${targetIdx}"]`) ||
                            document.querySelector(`[data-slide="${targetIdx}"]`) ||
                            document.querySelector('.slide.is-active, .slide.active');
                        const slideImgs = activeSlide ? Array.from(activeSlide.querySelectorAll('img')) : [];
                        const docImgs = Array.from(document.images || []);
                        const imgs = Array.from(new Set([...slideImgs, ...docImgs]));
                        await Promise.all(imgs.map(async (img) => {
                            try {
                                if (img.loading === 'lazy' || img.getAttribute('loading') === 'lazy') {
                                    img.loading = 'eager';
                                    img.setAttribute('loading', 'eager');
                                }
                                img.decoding = 'sync';
                                const rawSrc = img.getAttribute('src') || '';
                                if (img.complete && img.naturalWidth === 0 && rawSrc) {
                                    img.src = img.currentSrc || rawSrc;
                                }
                                if (!img.complete || img.naturalWidth === 0) {
                                    await new Promise(res => {
                                        const done = () => res();
                                        img.addEventListener('load', done, { once: true });
                                        img.addEventListener('error', done, { once: true });
                                        setTimeout(done, 5000);
                                    });
                                }
                                if (img.complete && img.naturalWidth > 0 && typeof img.decode === 'function') {
                                    await Promise.race([img.decode().catch(() => {}), new Promise(r => setTimeout(r, 2500))]);
                                }
                            } catch (_) {}
                        }));
                        await Promise.race([
                            new Promise(r => requestAnimationFrame(() => requestAnimationFrame(r))),
                            new Promise(r => setTimeout(r, 500)),
                        ]);
                    }""",
                    idx,
                )

                metrics = page.evaluate(
                    """([idx, total]) => {
                        const docEl = document.documentElement;
                        const imgs = Array.from(document.images || []).map(img => ({
                            src: img.getAttribute('src'),
                            complete: img.complete,
                            naturalWidth: img.naturalWidth,
                            naturalHeight: img.naturalHeight
                        }));
                        const svgs = Array.from(document.querySelectorAll('svg')).length;
                        const activeSlide =
                            document.querySelector(`[data-slide="${idx}"]`) ||
                            document.querySelector('.slide.is-active, .slide.active');
                        // 当前页的离线图表必须有实际内容。图形型内容仍需看成图核对。
                        const chartIssues = [];
                        const chartBoxes = activeSlide ? activeSlide.querySelectorAll('[data-yf-native-chart]') : [];
                        for (const box of chartBoxes) {
                            const id = box.getAttribute('data-yf-native-chart');
                            const seen = el => {
                                const r = el.getBoundingClientRect();
                                const cs = getComputedStyle(el);
                                if (!r.width || !r.height || r.right <= 0 || r.bottom <= 0 ||
                                    r.x >= innerWidth || r.y >= innerHeight || cs.visibility !== 'visible') return false;
                                for (let o = el; o; o = o.parentElement) {
                                    if (Number(getComputedStyle(o).opacity) === 0) return false;
                                }
                                return true;
                            };
                            const pixels = box.querySelectorAll('svg path,svg text,svg rect,svg line,svg circle,svg polygon,svg polyline,img,canvas');
                            const text = (box.innerText || '').trim();
                            const painted = Array.from(pixels).some(el => seen(el) && (el.tagName !== 'IMG' || el.naturalWidth > 0));
                            const table = box.querySelector('table');
                            if (!seen(box) || (!text && !painted)) {
                                chartIssues.push(id + ' 图框为空或不可见');
                            } else if (table) {
                                const bad = Array.from(table.querySelectorAll('td,th')).some(el => {
                                    const r = el.getBoundingClientRect();
                                    const area = box.getBoundingClientRect();
                                    return !seen(el) || el.scrollWidth > el.clientWidth + 3 ||
                                        r.left < area.left-3 || r.right > area.right+3 ||
                                        r.top < area.top-3 || r.bottom > area.bottom+3;
                                });
                                if (bad) chartIssues.push(id + ' 表格单元格越界或不可见');
                            }
                        }
                        const headerSelectors = [
                            'header', '.slide-header', '.deck-header', '.topbar', '.brand-lockup', '.header'
                        ];
                        let headerRect = null;
                        for (const sel of headerSelectors) {
                            const el = (activeSlide || document).querySelector(sel);
                            if (el) {
                                const r = el.getBoundingClientRect();
                                if (r.width > 0 && r.height > 0) {
                                    headerRect = {
                                        selector: sel,
                                        x: Math.round(r.x),
                                        y: Math.round(r.y),
                                        w: Math.round(r.width),
                                        h: Math.round(r.height)
                                    };
                                    break;
                                }
                            }
                        }
                        const counterRegex = new RegExp(`^0?${idx}\\\\s*\\\\/\\\\s*0?${total}$`);
                        const pageNumEl = Array.from((activeSlide || document).querySelectorAll('*')).find(
                            el => el.children.length === 0 && counterRegex.test((el.textContent || '').trim())
                        );
                        const pageNumRect = pageNumEl ? (() => {
                            const r = pageNumEl.getBoundingClientRect();
                            return {
                                text: pageNumEl.textContent.trim(),
                                x: Math.round(r.x),
                                y: Math.round(r.y),
                                w: Math.round(r.width),
                                h: Math.round(r.height)
                            };
                        })() : null;

                        const maxBorderRadius = (s) => Math.max(
                            parseFloat(s.borderTopLeftRadius || '0') || 0,
                            parseFloat(s.borderTopRightRadius || '0') || 0,
                            parseFloat(s.borderBottomRightRadius || '0') || 0,
                            parseFloat(s.borderBottomLeftRadius || '0') || 0,
                        );
                        const maxBorderWidth = (s) => Math.max(
                            parseFloat(s.borderTopWidth || '0') || 0,
                            parseFloat(s.borderRightWidth || '0') || 0,
                            parseFloat(s.borderBottomWidth || '0') || 0,
                            parseFloat(s.borderLeftWidth || '0') || 0,
                        );
                        const hasVisibleBg = (s) => {
                            const bg = (s.backgroundColor || '').trim().toLowerCase();
                            if (bg && bg !== 'transparent' && bg !== 'rgba(0, 0, 0, 0)' && !/^rgba\\(\\s*\\d+\\s*,\\s*\\d+\\s*,\\s*\\d+\\s*,\\s*0(?:\\.0+)?\\s*\\)$/.test(bg)) {
                                return true;
                            }
                            return Boolean(s.backgroundImage && s.backgroundImage !== 'none');
                        };
                        const visibleImages = Array.from((activeSlide || document).querySelectorAll('img'))
                            .filter(img => {
                                const cs = getComputedStyle(img);
                                if (cs.display === 'none' || cs.visibility === 'hidden' || parseFloat(cs.opacity || '1') <= 0.01) return false;
                                const r = img.getBoundingClientRect();
                                return img.complete && img.naturalWidth >= 80 && img.naturalHeight >= 80 && r.width >= 40 && r.height >= 40;
                            })
                            .map(img => {
                                const r = img.getBoundingClientRect();
                                const cs = getComputedStyle(img);
                                let framed = maxBorderRadius(cs) >= 4 || maxBorderWidth(cs) >= 1 || (cs.clipPath && cs.clipPath !== 'none');
                                const clippedEdges = { top: false, bottom: false, left: false, right: false };
                                let flipX = false;
                                let flipY = false;
                                const applyFlip = (s) => {
                                    if (s.transform && s.transform !== 'none' && typeof DOMMatrixReadOnly !== 'undefined') {
                                        try {
                                            const m = new DOMMatrixReadOnly(s.transform);
                                            if (m.a < -0.01) flipX = !flipX;
                                            if (m.d < -0.01) flipY = !flipY;
                                        } catch (_) {}
                                    }
                                };
                                applyFlip(cs);
                                let p = img.parentElement;
                                while (p && p !== activeSlide && p !== document.body) {
                                    const pcs = getComputedStyle(p);
                                    applyFlip(pcs);
                                    if (!framed) {
                                        if (pcs.clipPath && pcs.clipPath !== 'none') {
                                            framed = true;
                                        } else {
                                            const pr = p.getBoundingClientRect();
                                            const clipsX = pcs.overflowX === 'hidden' || pcs.overflowX === 'clip';
                                            const clipsY = pcs.overflowY === 'hidden' || pcs.overflowY === 'clip';
                                            if ((clipsX || clipsY) && (pr.width < window.innerWidth - 16 || pr.height < window.innerHeight - 16)) {
                                                if (maxBorderRadius(pcs) >= 4 || maxBorderWidth(pcs) >= 1 || hasVisibleBg(pcs)) {
                                                    framed = true;
                                                } else {
                                                    if (clipsY && r.top <= pr.top + 6) clippedEdges.top = true;
                                                    if (clipsY && r.bottom >= pr.bottom - 6) clippedEdges.bottom = true;
                                                    if (clipsX && r.left <= pr.left + 6) clippedEdges.left = true;
                                                    if (clipsX && r.right >= pr.right - 6) clippedEdges.right = true;
                                                }
                                            }
                                        }
                                    }
                                    p = p.parentElement;
                                }
                                let paintedX = r.x;
                                let paintedY = r.y;
                                let paintedW = r.width;
                                let paintedH = r.height;
                                if ((cs.objectFit === 'contain' || cs.objectFit === 'scale-down') && img.naturalWidth > 0 && img.naturalHeight > 0 && r.width > 0 && r.height > 0) {
                                    const natRatio = img.naturalWidth / img.naturalHeight;
                                    const boxRatio = r.width / r.height;
                                    let fitW = r.width;
                                    let fitH = r.height;
                                    if (cs.objectFit === 'scale-down' && img.naturalWidth <= r.width && img.naturalHeight <= r.height) {
                                        fitW = img.naturalWidth;
                                        fitH = img.naturalHeight;
                                    } else if (natRatio > boxRatio) {
                                        fitW = r.width;
                                        fitH = r.width / natRatio;
                                    } else {
                                        fitH = r.height;
                                        fitW = r.height * natRatio;
                                    }
                                    const posParts = (cs.objectPosition || '50% 50%').trim().split(/\\s+/);
                                    const parsePos = (tok, free) => {
                                        if (!tok || tok === 'center') return free * 0.5;
                                        if (tok === 'left' || tok === 'top') return 0;
                                        if (tok === 'right' || tok === 'bottom') return free;
                                        if (tok.endsWith('%')) return free * (parseFloat(tok) / 100);
                                        const px = parseFloat(tok);
                                        return Number.isFinite(px) ? px : free * 0.5;
                                    };
                                    paintedX = r.x + parsePos(posParts[0], r.width - fitW);
                                    paintedY = r.y + parsePos(posParts[1] || '50%', r.height - fitH);
                                    paintedW = fitW;
                                    paintedH = fitH;
                                }
                                return {
                                    src: img.getAttribute('src') || '',
                                    x: Math.round(paintedX),
                                    y: Math.round(paintedY),
                                    w: Math.round(paintedW),
                                    h: Math.round(paintedH),
                                    framed,
                                    clippedEdges,
                                    flipX,
                                    flipY,
                                };
                            });

                        const rootNode = activeSlide || document.body;
                        const allImgSrcs = Array.from(rootNode.querySelectorAll('img')).map(
                            img => img.getAttribute('src') || ''
                        );
                        let allVisibleImgCount = 0;
                        let fullBleedImgCount = 0;
                        const isHiddenImgTree = (el) => {
                            let cur = el;
                            while (cur && cur !== rootNode.parentElement) {
                                const ccs = getComputedStyle(cur);
                                if (ccs.display === 'none' || ccs.visibility === 'hidden' || parseFloat(ccs.opacity || '1') <= 0.01) {
                                    return true;
                                }
                                if (cur === rootNode) break;
                                cur = cur.parentElement;
                            }
                            return false;
                        };
                        const getEffectiveVisibility = (el) => {
                            let op = 1.0;
                            let cur = el;
                            while (cur && cur.nodeType === 1) {
                                const s = getComputedStyle(cur);
                                if (s.display === 'none' || s.visibility === 'hidden') return 0.0;
                                const o = parseFloat(s.opacity || '1');
                                if (Number.isFinite(o)) op *= o;
                                if (cur === rootNode) break;
                                cur = cur.parentElement;
                            }
                            return op;
                        };
                        const parseImgCssAlpha = (col) => {
                            if (!col) return 0;
                            const s = String(col).trim().toLowerCase();
                            if (!s || s === 'transparent') return 0;
                            const m = s.match(/rgba?\\(\\s*[\\d.]+\\s*[,\\s]\\s*[\\d.]+\\s*[,\\s]\\s*[\\d.]+\\s*(?:[,/]\\s*([\\d.]+%?)\\s*)?\\)/i);
                            if (!m) return 1;
                            if (m[1] === undefined) return 1;
                            if (m[1].endsWith('%')) return parseFloat(m[1]) / 100.0;
                            return parseFloat(m[1]);
                        };
                        const isClipOverflowVal = (v) => v === 'hidden' || v === 'clip' || v === 'scroll' || v === 'auto';
                        const hasCssRotOrSkew = (ecs) => {
                            if ((ecs.rotate && ecs.rotate !== 'none') || (ecs.scale && ecs.scale !== 'none')) return true;
                            const tf = ecs.transform;
                            if (!tf || tf === 'none') return false;
                            const m2 = tf.match(/^matrix\\(([^)]+)\\)$/);
                            const m3 = !m2 ? tf.match(/^matrix3d\\(([^)]+)\\)$/) : null;
                            let a = 1, b = 0, c = 0, d = 1;
                            if (m2) {
                                const p = m2[1].split(',').map(Number);
                                if (p.length === 6 && p.every(Number.isFinite)) [a, b, c, d] = p;
                            } else if (m3) {
                                const p = m3[1].split(',').map(Number);
                                if (p.length === 16 && p.every(Number.isFinite)) { a = p[0]; b = p[1]; c = p[4]; d = p[5]; }
                            }
                            const rotDeg = Math.atan2(b, a) * (180.0 / Math.PI);
                            const dot = Math.abs(a * c + b * d);
                            const l1 = Math.hypot(a, b), l2 = Math.hypot(c, d);
                            const normDot = (l1 > 1e-6 && l2 > 1e-6) ? (dot / (l1 * l2)) : dot;
                            return (Math.abs(rotDeg) > 0.5) || (dot > 0.02) || (normDot > 0.02);
                        };
                        const establishesFixedImgCB = (acs) => (
                            (acs.transform && acs.transform !== 'none') ||
                            (acs.rotate && acs.rotate !== 'none') ||
                            (acs.scale && acs.scale !== 'none') ||
                            (acs.translate && acs.translate !== 'none') ||
                            (acs.filter && acs.filter !== 'none') ||
                            (acs.backdropFilter && acs.backdropFilter !== 'none') ||
                            (acs.webkitBackdropFilter && acs.webkitBackdropFilter !== 'none') ||
                            (acs.perspective && acs.perspective !== 'none')
                        );
                        const establishesAbsImgCB = (acs) => acs.position !== 'static' || establishesFixedImgCB(acs);
                        const isImgClippedOutByAncestor = (imgEl, ir) => {
                            let curPos = getComputedStyle(imgEl).position;
                            let cur = imgEl.parentElement;
                            while (cur && cur !== rootNode) {
                                const acs = getComputedStyle(cur);
                                let skipsAnc = false;
                                if (curPos === 'fixed') {
                                    if (!establishesFixedImgCB(acs)) skipsAnc = true;
                                } else if (curPos === 'absolute') {
                                    if (!establishesAbsImgCB(acs)) skipsAnc = true;
                                }
                                if (!skipsAnc) {
                                    const cX = isClipOverflowVal(acs.overflowX) || isClipOverflowVal(acs.overflow);
                                    const cY = isClipOverflowVal(acs.overflowY) || isClipOverflowVal(acs.overflow);
                                    if (cX || cY) {
                                        const ar = cur.getBoundingClientRect();
                                        const isRot = hasCssRotOrSkew(acs);
                                        const bL = !isRot && acs.borderLeftStyle !== 'none' ? (parseFloat(acs.borderLeftWidth) || 0) : 0;
                                        const bR = !isRot && acs.borderRightStyle !== 'none' ? (parseFloat(acs.borderRightWidth) || 0) : 0;
                                        const bT = !isRot && acs.borderTopStyle !== 'none' ? (parseFloat(acs.borderTopWidth) || 0) : 0;
                                        const bB = !isRot && acs.borderBottomStyle !== 'none' ? (parseFloat(acs.borderBottomWidth) || 0) : 0;
                                        if (cX && (ir.right <= ar.left + bL + 0.5 || ir.left >= ar.right - bR - 0.5)) return true;
                                        if (cY && (ir.bottom <= ar.top + bT + 0.5 || ir.top >= ar.bottom - bB - 0.5)) return true;
                                    }
                                    curPos = acs.position;
                                }
                                cur = cur.parentElement;
                            }
                            return false;
                        };
                        const hasAtomicTransformedVisual = (el) => {
                            if ((el.textContent || '').trim().length > 0) return false;
                            const effOp = getEffectiveVisibility(el);
                            if (effOp >= 0.999) return false;
                            const er = el.getBoundingClientRect();
                            if (er.width <= 0.25 || er.height <= 0.25 || er.right <= 0.5 || er.left >= window.innerWidth - 0.5 || er.bottom <= 0.5 || er.top >= window.innerHeight - 0.5) return false;
                            const ecs = getComputedStyle(el);
                            if (!hasCssRotOrSkew(ecs)) return false;
                            const hasBgImg = Boolean(ecs.backgroundImage && ecs.backgroundImage !== 'none');
                            const hasBgCol = parseImgCssAlpha(ecs.backgroundColor) * effOp > 0.01;
                            const hasBdr = (
                                (ecs.borderTopStyle !== 'none' && (parseFloat(ecs.borderTopWidth) || 0) > 0.1 && parseImgCssAlpha(ecs.borderTopColor) * effOp > 0.01) ||
                                (ecs.borderRightStyle !== 'none' && (parseFloat(ecs.borderRightWidth) || 0) > 0.1 && parseImgCssAlpha(ecs.borderRightColor) * effOp > 0.01) ||
                                (ecs.borderBottomStyle !== 'none' && (parseFloat(ecs.borderBottomWidth) || 0) > 0.1 && parseImgCssAlpha(ecs.borderBottomColor) * effOp > 0.01) ||
                                (ecs.borderLeftStyle !== 'none' && (parseFloat(ecs.borderLeftWidth) || 0) > 0.1 && parseImgCssAlpha(ecs.borderLeftColor) * effOp > 0.01)
                            );
                            return hasBgImg || hasBgCol || hasBdr;
                        };
                        const findAtomicTransformedRoot = (imgEl) => {
                            let found = null;
                            let cur = imgEl.parentElement;
                            while (cur && cur !== rootNode) {
                                if (hasAtomicTransformedVisual(cur)) found = cur;
                                cur = cur.parentElement;
                            }
                            return found;
                        };
                        const countedAtomicRoots = new Set();
                        for (const img of Array.from(rootNode.querySelectorAll('img'))) {
                            if (img.hasAttribute('data-export-ignore')) continue;
                            if (isHiddenImgTree(img)) continue;
                            if (!img.complete || img.naturalWidth <= 0) continue;
                            const ir = img.getBoundingClientRect();
                            if (ir.width <= 1 || ir.height <= 1) continue;
                            if (ir.right <= 0.5 || ir.left >= window.innerWidth - 0.5 || ir.bottom <= 0.5 || ir.top >= window.innerHeight - 0.5) continue;
                            if (isImgClippedOutByAncestor(img, ir)) continue;
                            const atomicRoot = findAtomicTransformedRoot(img);
                            if (atomicRoot) {
                                if (!countedAtomicRoots.has(atomicRoot)) {
                                    countedAtomicRoots.add(atomicRoot);
                                    allVisibleImgCount++;
                                }
                                continue;
                            }
                            allVisibleImgCount++;
                            if (ir.left <= 2 && ir.top <= 2 && ir.width >= window.innerWidth - 4 && ir.height >= window.innerHeight - 4) {
                                fullBleedImgCount++;
                            }
                        }
                        const domTextLen = (() => {
                            const clone = rootNode.cloneNode(true);
                            clone.querySelectorAll('script, style, #nav, .deck-nav, .slide-nav, .nav-controls, .controls, .nav-pill, .page-num, .slide-num, .slide-index').forEach(el => el.remove());
                            return (clone.textContent || '').replace(/\\s+/g, '').length;
                        })();

                        const parseCssRgba = (str) => {
                            const raw = (str || '').trim().toLowerCase();
                            if (!raw || raw === 'transparent') return [0, 0, 0, 0];
                            const m = raw.match(/rgba?\\(\\s*([\\d.]+)[,\\s]+([\\d.]+)[,\\s]+([\\d.]+)(?:\\s*[,/]\\s*([\\d.]+%?))?\\s*\\)/);
                            if (!m) return null;
                            let a = 1.0;
                            if (m[4] !== undefined) {
                                a = m[4].endsWith('%') ? (parseFloat(m[4]) / 100.0) : parseFloat(m[4]);
                            }
                            return [
                                Math.max(0, Math.min(255, Math.round(parseFloat(m[1])))),
                                Math.max(0, Math.min(255, Math.round(parseFloat(m[2])))),
                                Math.max(0, Math.min(255, Math.round(parseFloat(m[3])))),
                                Number.isFinite(a) ? Math.max(0, Math.min(1, a)) : 1.0,
                            ];
                        };
                        const isIgnoredNode = (el) => {
                            if (!el || el.nodeType !== 1) return true;
                            if (el.closest('script, style, noscript, svg, [aria-hidden="true"], #nav, .deck-nav, .slide-nav, .nav-controls, .deck-controls, .controls, .nav-pill')) return true;
                            return false;
                        };
                        const getClipBounds = (startEl) => {
                            let left = 0;
                            let top = 0;
                            let right = window.innerWidth;
                            let bottom = window.innerHeight;
                            let cur = startEl;
                            while (cur && cur.nodeType === 1) {
                                const s = getComputedStyle(cur);
                                const ox = (s.overflowX || '').toLowerCase();
                                const oy = (s.overflowY || '').toLowerCase();
                                const clipsX = ox === 'hidden' || ox === 'clip' || ox === 'scroll' || ox === 'auto';
                                const clipsY = oy === 'hidden' || oy === 'clip' || oy === 'scroll' || oy === 'auto';
                                if (clipsX || clipsY) {
                                    const cr = cur.getBoundingClientRect();
                                    if (clipsX) {
                                        left = Math.max(left, cr.left);
                                        right = Math.min(right, cr.right);
                                    }
                                    if (clipsY) {
                                        top = Math.max(top, cr.top);
                                        bottom = Math.min(bottom, cr.bottom);
                                    }
                                }
                                if (s.clip && /^rect\\(\\s*0(?:px)?[,\\s]+0(?:px)?[,\\s]+0(?:px)?[,\\s]+0(?:px)?\\s*\\)$/i.test(s.clip.trim())) {
                                    return { left: 0, top: 0, right: 0, bottom: 0 };
                                }
                                if (cur === rootNode) break;
                                cur = cur.parentElement;
                            }
                            return { left, top, right, bottom };
                        };
                        const slideAreaPx = Math.max(1, window.innerWidth * window.innerHeight);
                        const domOrderMap = new Map();
                        const cardIdByEl = new Map();
                        const visualCards = [];
                        const allEls = Array.from(rootNode.querySelectorAll('*'));
                        allEls.forEach((el, ordIdx) => {
                            domOrderMap.set(el, ordIdx + 1);
                            if (el === activeSlide || el === document.body || el === document.documentElement) return;
                            if (isIgnoredNode(el)) return;
                            const tag = (el.tagName || '').toUpperCase();
                            if (tag === 'IMG' || tag === 'BR' || tag === 'HR' || tag === 'SOURCE' || tag === 'PICTURE') return;
                            const cs = getComputedStyle(el);
                            if (cs.display === 'inline' || cs.display === 'none' || cs.visibility === 'hidden') return;
                            const effOp = getEffectiveVisibility(el);
                            if (effOp < 0.30) return;
                            const r = el.getBoundingClientRect();
                            if (r.width < 140 || r.height < 56) return;
                            const area = r.width * r.height;
                            if (area < 0.025 * slideAreaPx || area > 0.82 * slideAreaPx) return;
                            const bgRgba = parseCssRgba(cs.backgroundColor);
                            const hasOpaqueBg = Boolean(
                                (bgRgba && bgRgba[3] * effOp >= 0.70)
                                || (cs.backgroundImage && cs.backgroundImage !== 'none' && effOp >= 0.70)
                            );
                            const borderSides = ['Top', 'Right', 'Bottom', 'Left'];
                            let visibleBorderSides = 0;
                            for (const side of borderSides) {
                                const bw = parseFloat(cs[`border${side}Width`] || '0') || 0;
                                const bs = (cs[`border${side}Style`] || 'none').toLowerCase();
                                if (bw >= 1.5 && bs !== 'none' && bs !== 'hidden') {
                                    const bc = parseCssRgba(cs[`border${side}Color`]);
                                    if (bc && bc[3] * effOp >= 0.25) {
                                        visibleBorderSides += 1;
                                    }
                                }
                            }
                            const hasVisibleBorder = visibleBorderSides >= 2;
                            if (!hasOpaqueBg && !hasVisibleBorder) return;
                            const cid = `card-${visualCards.length}`;
                            cardIdByEl.set(el, cid);
                            visualCards.push({
                                id: cid,
                                x: Math.round(r.x * 10) / 10,
                                y: Math.round(r.y * 10) / 10,
                                w: Math.round(r.width * 10) / 10,
                                h: Math.round(r.height * 10) / 10,
                                domOrder: ordIdx + 1,
                            });
                        });

                        const visibleTextBoxes = [];
                        const walker = document.createTreeWalker(rootNode, NodeFilter.SHOW_TEXT);
                        let tNode = walker.nextNode();
                        while (tNode) {
                            const txt = (tNode.nodeValue || '').replace(/\\s+/g, ' ').trim();
                            if (txt.length >= 1) {
                                const el = tNode.parentElement;
                                if (el && !isIgnoredNode(el)) {
                                    const cs = getComputedStyle(el);
                                    const effOp = getEffectiveVisibility(el);
                                    const fs = parseFloat(cs.fontSize || '0') || 0;
                                    const col = parseCssRgba(cs.color);
                                    const bgClip = (cs.webkitBackgroundClip || cs.backgroundClip || '').toLowerCase();
                                    const textFill = parseCssRgba(cs.webkitTextFillColor);
                                    const isClipText = bgClip === 'text' || (textFill && textFill[3] < 0.15);
                                    const effAlpha = col ? Math.max(0, Math.min(1, col[3] * effOp)) : 0;
                                    if (effAlpha >= 0.30 && fs >= 12 && !isClipText) {
                                        const clipBounds = getClipBounds(el);
                                        const range = document.createRange();
                                        range.selectNodeContents(tNode);
                                        const rawRects = Array.from(range.getClientRects())
                                            .map(r => ({
                                                left: Math.max(r.left, clipBounds.left),
                                                top: Math.max(r.top, clipBounds.top),
                                                right: Math.min(r.right, clipBounds.right),
                                                bottom: Math.min(r.bottom, clipBounds.bottom),
                                            }))
                                            .filter(r => (r.right - r.left) >= 2 && (r.bottom - r.top) >= 4);
                                        const lineRects = [];
                                        for (const r of rawRects) {
                                            const prev = lineRects.length ? lineRects[lineRects.length - 1] : null;
                                            if (prev && Math.abs(r.top - prev.top) <= Math.max(4, fs * 0.45)) {
                                                const nx0 = Math.min(prev.left, r.left);
                                                const ny0 = Math.min(prev.top, r.top);
                                                const nx1 = Math.max(prev.right, r.right);
                                                const ny1 = Math.max(prev.bottom, r.bottom);
                                                prev.left = nx0;
                                                prev.top = ny0;
                                                prev.right = nx1;
                                                prev.bottom = ny1;
                                            } else {
                                                lineRects.push({ left: r.left, top: r.top, right: r.right, bottom: r.bottom });
                                            }
                                        }
                                        const ancestorCardIds = [];
                                        let p = el;
                                        while (p && p !== activeSlide && p !== document.body) {
                                            const cid = cardIdByEl.get(p);
                                            if (cid) ancestorCardIds.push(cid);
                                            p = p.parentElement;
                                        }
                                        const fwRaw = cs.fontWeight || '400';
                                        const fw = fwRaw === 'bold' ? 700 : (parseInt(fwRaw, 10) || 400);
                                        const ws = (cs.whiteSpace || '').toLowerCase();
                                        const isNowrap = ws.includes('nowrap') || ws === 'pre';
                                        const ord = domOrderMap.get(el) || 0;
                                        for (const lr of lineRects) {
                                            const lw = lr.right - lr.left;
                                            const lh = lr.bottom - lr.top;
                                            if (lw < 4 || lh < 4) continue;
                                            visibleTextBoxes.push({
                                                id: `tb-${visibleTextBoxes.length}`,
                                                text: txt.slice(0, 80),
                                                x: Math.round(lr.left * 10) / 10,
                                                y: Math.round(lr.top * 10) / 10,
                                                w: Math.round(lw * 10) / 10,
                                                h: Math.round(lh * 10) / 10,
                                                colorRgb: [col[0], col[1], col[2]],
                                                alpha: Math.round(effAlpha * 1000) / 1000,
                                                fontSize: Math.round(fs * 10) / 10,
                                                fontWeight: fw,
                                                isNowrap,
                                                ancestorCardIds,
                                                domOrder: ord,
                                            });
                                        }
                                    }
                                }
                            }
                            tNode = walker.nextNode();
                        }

                        const expensiveSvgFilters = [];
                        const seenSvgFilters = new Set();
                        const canonicalSvgPrim = {
                            feturbulence: 'feTurbulence',
                            fedisplacementmap: 'feDisplacementMap',
                            feconvolvematrix: 'feConvolveMatrix',
                        };
                        const recordExpensiveFilter = (source, primKey, selector) => {
                            const prim = canonicalSvgPrim[primKey] || primKey;
                            const key = `${source}|${prim}|${selector}`;
                            if (seenSvgFilters.has(key) || expensiveSvgFilters.length >= 12) return;
                            seenSvgFilters.add(key);
                            expensiveSvgFilters.push({ source, primitive: prim, selector });
                        };
                        const describeNode = (el, pseudo) => {
                            if (!el || el.nodeType !== 1) return pseudo ? `slide${pseudo}` : 'slide';
                            const tag = (el.localName || el.tagName || 'el').toLowerCase();
                            const idPart = el.id ? `#${el.id}` : '';
                            const clsRaw = typeof el.className === 'string'
                                ? el.className
                                : (el.className && typeof el.className.baseVal === 'string' ? el.className.baseVal : '');
                            const clsFirst = clsRaw.trim().split(/\\s+/).filter(Boolean).slice(0, 2).map(c => `.${c}`).join('');
                            return `${tag}${idPart}${clsFirst}${pseudo || ''}`;
                        };
                        const decodeSvgDataUris = (rawStr) => {
                            if (!rawStr || rawStr === 'none') return '';
                            const lower = rawStr.toLowerCase();
                            if (!lower.includes('data:image/svg+xml')) return '';
                            const chunks = [];
                            let pos = 0;
                            while (pos < rawStr.length) {
                                const start = lower.indexOf('data:image/svg+xml', pos);
                                if (start < 0) break;
                                const quote = start > 0 && (rawStr[start - 1] === '"' || rawStr[start - 1] === "'") ? rawStr[start - 1] : '';
                                let end = rawStr.length;
                                if (quote) {
                                    let idxQ = start;
                                    while (idxQ < rawStr.length) {
                                        const nxt = rawStr.indexOf(quote, idxQ);
                                        if (nxt < 0) break;
                                        if (rawStr[nxt - 1] !== '\\\\') {
                                            end = nxt;
                                            break;
                                        }
                                        idxQ = nxt + 1;
                                    }
                                } else if (start > 0 && rawStr.slice(Math.max(0, start - 6), start).toLowerCase().includes('url(')) {
                                    let depth = 1;
                                    let idxP = start;
                                    while (idxP < rawStr.length) {
                                        const ch = rawStr[idxP];
                                        if (ch === '(') depth += 1;
                                        else if (ch === ')') {
                                            depth -= 1;
                                            if (depth === 0) {
                                                end = idxP;
                                                break;
                                            }
                                        }
                                        idxP += 1;
                                    }
                                }
                                const uri = rawStr.slice(start, end);
                                pos = Math.max(end, start + 18);
                                const comma = uri.indexOf(',');
                                if (comma < 0) continue;
                                const meta = uri.slice(0, comma).toLowerCase();
                                const body = uri.slice(comma + 1);
                                if (meta.includes(';base64')) {
                                    const b64Raw = body.split('#')[0];
                                    try {
                                        chunks.push(atob(b64Raw.replace(/\\s+/g, '')));
                                    } catch (_) {
                                        try { chunks.push(atob(decodeURIComponent(b64Raw).replace(/\\s+/g, ''))); } catch (_) {}
                                    }
                                } else {
                                    try {
                                        chunks.push(decodeURIComponent(body));
                                    } catch (_) {
                                        chunks.push(body.replace(/%([0-9a-fA-F]{2})/g, (_, h) => String.fromCharCode(parseInt(h, 16))));
                                    }
                                }
                            }
                            return chunks.join('\\n');
                        };
                        const checkCssSvgFilterValue = (rawVal, source, selector) => {
                            if (!rawVal || rawVal === 'none') return;
                            const decoded = decodeSvgDataUris(rawVal);
                            if (decoded) {
                                const matches = decoded.match(/(?:feturbulence|fedisplacementmap|feconvolvematrix)/gi);
                                if (matches) {
                                    for (const m of matches) {
                                        recordExpensiveFilter(source, m.toLowerCase(), selector);
                                    }
                                }
                            }
                            if (source === 'css-filter' && rawVal.includes('#')) {
                                const refRe = /url\\(\\s*["']?[^)"']*#([^)"'\\s]+)["']?\\s*\\)/gi;
                                let rm;
                                while ((rm = refRe.exec(rawVal)) !== null) {
                                    const target = document.getElementById(rm[1]);
                                    if (target && !rootNode.contains(target)) {
                                        for (const desc of [target, ...Array.from(target.querySelectorAll('*'))]) {
                                            const dln = (desc.localName || desc.tagName || '').toLowerCase();
                                            if (canonicalSvgPrim[dln]) {
                                                recordExpensiveFilter('referenced-svg-filter', dln, selector);
                                            }
                                        }
                                    }
                                }
                            }
                        };
                        const ancestorNodes = [];
                        let anc = rootNode ? rootNode.parentElement : null;
                        while (anc && anc.nodeType === 1) {
                            ancestorNodes.push(anc);
                            anc = anc.parentElement;
                        }
                        const pseudoBackdrops = new Set();
                        const svgScanNodes = [...ancestorNodes, rootNode, ...allEls];
                        for (const el of svgScanNodes) {
                            if (!el || el.nodeType !== 1) continue;
                            const ln = (el.localName || el.tagName || '').toLowerCase();
                            const sel = describeNode(el, '');
                            if (canonicalSvgPrim[ln]) {
                                recordExpensiveFilter('inline-svg', ln, sel);
                            }
                            if (ln === 'img') {
                                const imgSrc = el.getAttribute('src') || '';
                                if (imgSrc.toLowerCase().includes('data:image/svg+xml')) {
                                    checkCssSvgFilterValue(imgSrc, 'img-data-svg', sel);
                                }
                            }
                            const attrFilter = el.getAttribute('filter') || '';
                            if (attrFilter && attrFilter.includes('#')) {
                                checkCssSvgFilterValue(attrFilter, 'css-filter', sel);
                            }
                            const cs = getComputedStyle(el);
                            checkCssSvgFilterValue(cs.backgroundImage, 'css-background-image', sel);
                            checkCssSvgFilterValue(cs.filter, 'css-filter', sel);
                            for (const pseudo of ['::before', '::after']) {
                                const pcs = getComputedStyle(el, pseudo);
                                if (pcs && pcs.content && pcs.content !== 'none') {
                                    if (pcs.backgroundImage !== 'none' && pcs.display !== 'none' &&
                                        pcs.visibility === 'visible' && Number(pcs.opacity)) pseudoBackdrops.add(el);
                                    const psel = describeNode(el, pseudo);
                                    checkCssSvgFilterValue(pcs.backgroundImage, 'css-background-image', psel);
                                    checkCssSvgFilterValue(pcs.filter, 'css-filter', psel);
                                }
                            }
                        }

                        // 按需探测复杂背景（照片/渐变/斜纹/半透明层）上的文本、图例与关键细线；纯色页不触发额外背景截图
                        const parseRgb = (raw) => {
                            const m = String(raw || '').match(/rgba?\\(\\s*([\\d.]+)\\s*,\\s*([\\d.]+)\\s*,\\s*([\\d.]+)(?:\\s*,\\s*([\\d.]+))?\\s*\\)/i);
                            if (!m) return null;
                            return [Math.round(Number(m[1])), Math.round(Number(m[2])), Math.round(Number(m[3])), m[4] === undefined ? 1 : Number(m[4])];
                        };
                        const overlaps = (a, b) => a.left < b.right && a.right > b.left && a.top < b.bottom && a.bottom > b.top;
                        const complexLayers = [];
                        for (const el of [rootNode, ...allEls]) {
                            const cs = getComputedStyle(el);
                            const rgba = parseRgb(cs.backgroundColor);
                            if (!pseudoBackdrops.has(el) && cs.backgroundImage === 'none' &&
                                !(el.tagName === 'IMG' && el.naturalWidth || el.tagName === 'CANVAS') &&
                                !(rgba && rgba[3] > 0.02 && rgba[3] < 0.96)) continue;
                            const r = el.getBoundingClientRect();
                            if (r.width >= 12 && r.height >= 12 && cs.visibility === 'visible' && Number(cs.opacity))
                                complexLayers.push(r);
                        }
                        const bgRiskTargets = [];
                        if (complexLayers.length) {
                            for (const el of allEls) {
                                const r = el.getBoundingClientRect();
                                if (r.width < 4 || r.height < 4 || r.right <= 0 || r.bottom <= 0 || r.left >= innerWidth || r.top >= innerHeight) continue;
                                const cs = getComputedStyle(el);
                                if (cs.display === 'none' || cs.visibility === 'hidden' || Number(cs.opacity) === 0) continue;
                                const directText = Array.from(el.childNodes)
                                    .filter(n => n.nodeType === 3)
                                    .map(n => n.textContent || '')
                                    .join('')
                                    .trim();
                                const explicitCheck = el.hasAttribute('data-yf-contrast-check');
                                const selfBg = parseRgb(cs.backgroundColor);
                                if (selfBg && selfBg[3] >= 0.98 && cs.backgroundImage === 'none' && !pseudoBackdrops.has(el)) continue;
                                const hasLineBorder = ['Top', 'Right', 'Bottom', 'Left'].some(
                                    side => parseFloat(cs['border' + side + 'Width']) >= 0.75);
                                const isHollowOutline = hasLineBorder && (!selfBg || selfBg[3] < 0.2) && !directText && r.width <= 120 && r.height <= 120;
                                if (!directText && !isHollowOutline && !explicitCheck) continue;
                                if (!complexLayers.some(rect => overlaps(r, rect))) continue;
                                const fgRgba = parseRgb(isHollowOutline ? (cs.borderTopColor || cs.color) : cs.color);
                                const alpha = fgRgba && fgRgba[3] * getEffectiveVisibility(el);
                                if (!alpha) continue;
                                const fontSize = parseFloat(cs.fontSize || '16') || 16;
                                const isLegend = Boolean(el.closest('[data-yf-legend], .legend, figcaption')) || /图例|legend/i.test(el.className || '');
                                const role = isHollowOutline || el.getAttribute('data-yf-contrast-check') === 'line'
                                    ? 'line'
                                    : (isLegend ? 'legend' : (fontSize >= 36 ? 'large_text' : 'text'));
                                el.setAttribute('data-yf-bg-target', role);
                                bgRiskTargets.push({
                                    role,
                                    alpha,
                                    selector: describeNode(el, ''),
                                    text: directText.slice(0, 40),
                                    bbox: [Math.floor(r.left), Math.floor(r.top), Math.ceil(r.right), Math.ceil(r.bottom)],
                                    fg_rgb: [fgRgba[0], fgRgba[1], fgRgba[2]],
                                    threshold: role === 'line' ? 3.0 : 4.5,
                                    sample_mode: role === 'line' ? 'edge' : 'area',
                                });
                            }
                        }

                        return {
                            innerWidth: window.innerWidth,
                            innerHeight: window.innerHeight,
                            scrollWidth: docEl.scrollWidth,
                            scrollHeight: docEl.scrollHeight,
                            overflowX: docEl.scrollWidth > window.innerWidth,
                            overflowY: docEl.scrollHeight > window.innerHeight,
                            brokenImages: imgs.filter(i => !i.complete || i.naturalWidth === 0),
                            imageCount: imgs.length,
                            allVisibleImgCount,
                            fullBleedImgCount,
                            visibleImages,
                            visibleTextBoxes,
                            visualCards,
                            expensiveSvgFilters,
                            allImgSrcs,
                            domTextLen,
                            svgCount: svgs,
                            chartIssues,
                            bgRiskTargets,
                            headerRect,
                            pageNumRect,
                        };
                    }""",
                    [idx, slide_count],
                )

                shot_path = out_dir / f"html-s{idx}.png"
                _safe_page_screenshot(page, shot_path, timeout_ms=15000)

                # 仅在探测到复杂背景（照片/渐变/斜纹/透明叠层）压字或压细线时，按需执行 1 次背景采样
                bg_targets = metrics.get("bgRiskTargets") or []
                slide_bg_risks: list[dict[str, Any]] = []
                if bg_targets:
                    t_bg0 = time.perf_counter()
                    style_tag = None
                    try:
                        # 保留文字自身的底图。轮廓需要整体隐藏，避免把过渡中的边框当成背景。
                        style_tag = page.add_style_tag(content=(
                            "[data-yf-bg-target]{-webkit-text-fill-color:transparent!important;text-shadow:none!important}"
                            "[data-yf-bg-target=line]{visibility:hidden!important}"
                        ))
                        bg_bytes = page.screenshot(timeout=15000)
                        bg_audit_stats["extra_renders"] += 1
                        bg_audit_stats["pages_sampled"].append(idx)
                        with Image.open(BytesIO(bg_bytes)) as raw_bg:
                            bg_shot_path = out_dir / f"html-s{idx}-bg.png"
                            slide_bg_risks = analyze_region_background_risks(
                                raw_bg, bg_targets, slide_number=idx, bg_image_path=str(bg_shot_path)
                            )
                            if slide_bg_risks:
                                raw_bg.save(bg_shot_path)
                    except Exception:
                        slide_bg_risks = [{
                            "slide": idx,
                            "role": "region",
                            "selector": "slide",
                            "text": "",
                            "bbox": [0, 0, width, height],
                            "min_contrast": None,
                            "max_contrast": None,
                            "threshold": 4.5,
                            "status": "manual_review",
                            "suggestion": "背景采样异常，无法还原真实底色，请人工核对成图，不编造分数。",
                            "bg_image": None,
                        }]
                    finally:
                        if style_tag is not None:
                            try:
                                style_tag.evaluate("el => el.remove()")
                            except Exception:
                                pass
                        try:
                            page.evaluate("() => document.querySelectorAll('[data-yf-bg-target]').forEach(n => n.removeAttribute('data-yf-bg-target'))")
                        except Exception:
                            pass
                        bg_audit_stats["extra_ms"] += round((time.perf_counter() - t_bg0) * 1000.0, 1)

                page.remove_listener("console", on_console)
                page.remove_listener("pageerror", on_pageerror)
                page.remove_listener("requestfailed", on_req_failed)

                results.append(
                    {
                        "slide": idx,
                        "screenshot": str(shot_path),
                        "metrics": metrics,
                        "background_risks": slide_bg_risks,
                        "console_errors": console_errors,
                        "page_errors": page_errors,
                        "failed_requests": failed_requests,
                    }
                )

            # Mandatory non-native interactive viewport scaling check (without ?slide=N)
            if width > height:
                vp_w, vp_h = 1120, 680
            elif width < height:
                vp_w, vp_h = 680, 900
            else:
                vp_w, vp_h = 820, 680
            vp_context = browser.new_context(
                viewport={"width": vp_w, "height": vp_h},
                device_scale_factor=1,
            )
            vp_context.set_default_timeout(15000)
            _attach_local_font_route_guard(vp_context)
            vp_page = vp_context.new_page()
            vp_console_errors: list[str] = []
            vp_page_errors: list[str] = []
            vp_page.on(
                "console",
                lambda msg: vp_console_errors.append(msg.text)
                if (msg.type == "error" and "favicon.ico" not in msg.text)
                else None,
            )
            vp_page.on("pageerror", lambda err: vp_page_errors.append(str(err)))
            vp_url = f"http://127.0.0.1:{port}/{rel_url}"
            vp_page.goto(vp_url, wait_until="domcontentloaded", timeout=20000)
            vp_page.evaluate(
                """async () => {
                    if (document.fonts && document.fonts.ready) {
                        await Promise.race([document.fonts.ready, new Promise(r => setTimeout(r, 2500))]);
                    }
                    await Promise.race([
                        new Promise(r => requestAnimationFrame(() => requestAnimationFrame(r))),
                        new Promise(r => setTimeout(r, 500)),
                    ]);
                }"""
            )
            vp_page.wait_for_timeout(200)
            interactive_check = vp_page.evaluate(
                """() => {
                    const selectors = ['.deck-stage', '[data-stage]', '#deck-stage', '.stage', 'main'];
                    let stageEl = null;
                    let matchedSelector = null;
                    for (const sel of selectors) {
                        const el = document.querySelector(sel);
                        if (el) {
                            const rect = el.getBoundingClientRect();
                            if (rect.width > 0 && rect.height > 0) {
                                stageEl = el;
                                matchedSelector = sel;
                                break;
                            }
                        }
                    }
                    const slideEl = Array.from(
                        document.querySelectorAll('.slide.is-active, .slide.active, [data-slide="1"], section')
                    ).find(el => {
                        const r = el.getBoundingClientRect();
                        return r.width > 0 && r.height > 0;
                    }) || null;
                    const targetEl = stageEl || slideEl;
                    const rect = targetEl ? targetEl.getBoundingClientRect() : null;
                    const slideRect = slideEl ? slideEl.getBoundingClientRect() : null;
                    const docEl = document.documentElement;
                    return {
                        viewport: { width: window.innerWidth, height: window.innerHeight },
                        matchedSelector,
                        stageOffset: targetEl ? {
                            width: targetEl.offsetWidth,
                            height: targetEl.offsetHeight,
                        } : null,
                        slideOffset: slideEl ? {
                            width: slideEl.offsetWidth,
                            height: slideEl.offsetHeight,
                        } : null,
                        stageRect: rect ? {
                            left: Math.round(rect.left * 10) / 10,
                            top: Math.round(rect.top * 10) / 10,
                            right: Math.round(rect.right * 10) / 10,
                            bottom: Math.round(rect.bottom * 10) / 10,
                            width: Math.round(rect.width * 10) / 10,
                            height: Math.round(rect.height * 10) / 10,
                        } : null,
                        slideRect: slideRect ? {
                            left: Math.round(slideRect.left * 10) / 10,
                            top: Math.round(slideRect.top * 10) / 10,
                            right: Math.round(slideRect.right * 10) / 10,
                            bottom: Math.round(slideRect.bottom * 10) / 10,
                            width: Math.round(slideRect.width * 10) / 10,
                            height: Math.round(slideRect.height * 10) / 10,
                        } : null,
                        scrollWidth: docEl.scrollWidth,
                        scrollHeight: docEl.scrollHeight,
                    };
                }"""
            )
            vp_shot = out_dir / f"interactive-{vp_w}x{vp_h}.png"
            _safe_page_screenshot(vp_page, vp_shot, timeout_ms=15000)
            interactive_check["screenshot"] = str(vp_shot)
            interactive_check["console_errors"] = vp_console_errors
            interactive_check["page_errors"] = vp_page_errors
            vp_context.close()
            if owns_browser:
                browser.close()
    finally:
        server.shutdown()
        server.server_close()

    def _detect_transparent_edge_clip(img_path: Path, alpha_threshold: int = 160) -> dict[str, tuple[int, float]]:
        try:
            with Image.open(img_path) as raw_im:
                if raw_im.mode not in ("RGBA", "LA", "PA") and "transparency" not in raw_im.info:
                    return {}
                rgba = raw_im.convert("RGBA")
                w, h = rgba.size
                if w < 16 or h < 16:
                    return {}
                alpha = rgba.getchannel("A")
                lo, _ = alpha.getextrema()
                if lo >= 248:
                    return {}
                px = alpha.load()
                edges = {
                    "top": [max(int(px[x, 0]), int(px[x, min(1, h - 1)])) for x in range(w)],
                    "bottom": [max(int(px[x, h - 1]), int(px[x, max(0, h - 2)])) for x in range(w)],
                    "left": [max(int(px[0, y]), int(px[min(1, w - 1), y])) for y in range(h)],
                    "right": [max(int(px[w - 1, y]), int(px[max(0, w - 2), y])) for y in range(h)],
                }
        except Exception:
            return {}
        stats: dict[str, tuple[int, float]] = {}
        for side_name, vals in edges.items():
            max_run = 0
            cur = 0
            for a in vals:
                if a >= alpha_threshold:
                    cur += 1
                    if cur > max_run:
                        max_run = cur
                else:
                    cur = 0
            stats[side_name] = (max_run, max_run / float(max(1, len(vals))))
        return stats

    baked_ref_re = re.compile(
        r"assets/reference/(?:s\d+|deck-2x2|overview[^\s\"'()]*)\.(?:png|jpe?g|webp)",
        re.IGNORECASE,
    )
    crop_cutout_re = re.compile(r"(?:^|/)assets/(?:crops|cutouts)/", re.IGNORECASE)
    residual_text_cache: dict[Path, dict[str, Any]] = {}
    slide_area = float(max(1, width * height))
    issues: list[str] = []
    warnings: list[str] = []
    for item in results:
        m = item["metrics"]
        if m["overflowX"] or m["overflowY"]:
            issues.append(f"Slide {item['slide']}: viewport overflow ({m['scrollWidth']}x{m['scrollHeight']})")
        if m["brokenImages"]:
            issues.append(f"Slide {item['slide']}: {len(m['brokenImages'])} broken images")
        if item["page_errors"]:
            issues.append(f"Slide {item['slide']}: page errors {item['page_errors']}")

        for problem in m.get("chartIssues", []):
            issues.append(f"Slide {item['slide']}: {problem}")
        expensive_filters = m.get("expensiveSvgFilters") or []
        if expensive_filters:
            summary = ", ".join(
                f"{f.get('primitive', 'svg-filter')} ({f.get('source', 'dom')} on {f.get('selector', 'slide')})"
                for f in expensive_filters[:4]
            )
            issues.append(
                f"Slide {item['slide']}: expensive-svg-filter — detected expensive SVG filter(s): {summary}; "
                "remove feTurbulence/feDisplacementMap/feConvolveMatrix and use lightweight CSS gradients or assets/plates/."
            )

        baked_hits = sorted(
            {
                src
                for src in (m.get("allImgSrcs") or [])
                if baked_ref_re.search(str(src or ""))
            }
        )
        if baked_hits:
            issues.append(
                f"Slide {item['slide']}: baked-reference-embed — embedded text-baked Stage-1 reference draft(s) "
                f"{baked_hits!r}; extract clean illustrations into assets/crops/ or text-free backdrops into "
                f"assets/plates/ and render all text natively in HTML."
            )

        vis_imgs = m.get("visibleImages") or []
        dom_text_len = int(m.get("domTextLen") or 0)
        has_full_bleed_img = any(
            (int(im_info.get("w") or 0) * int(im_info.get("h") or 0)) >= 0.70 * slide_area
            for im_info in vis_imgs
        )
        if has_full_bleed_img and dom_text_len < 2:
            issues.append(
                f"Slide {item['slide']}: image-only-slide — full-bleed <img> covers >=70% of canvas with "
                f"near-zero editable HTML text (domTextLen={dom_text_len}); rebuild text and labels as native HTML."
            )
        checked_residual_paths: set[Path] = set()
        for im_info in vis_imgs:
            src_raw = str(im_info.get("src") or "").split("?", 1)[0].split("#", 1)[0]
            if not src_raw or src_raw.startswith(("http://", "https://", "data:")):
                continue
            cand_abs = (html_path.parent / src_raw).resolve()
            if not cand_abs.is_file():
                continue
            src_norm = src_raw.replace("\\", "/")
            if (
                cand_abs not in checked_residual_paths
                and (crop_cutout_re.search(src_norm) or crop_cutout_re.search(cand_abs.as_posix()))
            ):
                checked_residual_paths.add(cand_abs)
                res_txt = residual_text_cache.get(cand_abs)
                if res_txt is None:
                    try:
                        with Image.open(cand_abs) as crop_im:
                            res_txt = ca.detect_residual_crop_text(crop_im)
                    except Exception:
                        res_txt = {"has_residual_text": False, "edges": [], "bands": []}
                    residual_text_cache[cand_abs] = res_txt
                if res_txt.get("has_residual_text"):
                    edges_lbl = "/".join(res_txt.get("edges") or [])
                    band_desc = ", ".join(
                        f"{b['edge']}({b['glyph_count']} glyphs, h={b['band_height']}px, gap={b['gap_px']}px)"
                        for b in (res_txt.get("bands") or [])
                    )
                    issues.append(
                        f"Slide {item['slide']}: residual-crop-text — transparent <img> {cand_abs.name!r} "
                        f"contains a detached glyph-like text band near the {edges_lbl.upper()} edge ({band_desc}); "
                        "tighten the crop bbox away from slide text or re-extract a clean cutout."
                    )
            ix, iy, iw, ih = int(im_info["x"]), int(im_info["y"]), int(im_info["w"]), int(im_info["h"])
            if ix <= 4 and iy <= 4 and iw >= width - 8 and ih >= height - 8:
                continue
            edge_stats = _detect_transparent_edge_clip(cand_abs)
            if not edge_stats:
                continue
            # Standard rounded-rect window/card screenshots have all 4 straight edges >= 80% opaque with transparent corners — NOT chopped cutouts
            if all(edge_stats.get(side, (0, 0.0))[1] >= 0.80 for side in ("top", "bottom", "left", "right")):
                continue

            def _abuts_sibling(side_name: str) -> bool:
                for other in vis_imgs:
                    if other is im_info:
                        continue
                    ox, oy, ow, oh = int(other["x"]), int(other["y"]), int(other["w"]), int(other["h"])
                    if side_name == "top" and abs((oy + oh) - iy) <= 4 and min(ix + iw, ox + ow) - max(ix, ox) >= 24:
                        return True
                    if side_name == "bottom" and abs(oy - (iy + ih)) <= 4 and min(ix + iw, ox + ow) - max(ix, ox) >= 24:
                        return True
                    if side_name == "left" and abs((ox + ow) - ix) <= 4 and min(iy + ih, oy + oh) - max(iy, oy) >= 24:
                        return True
                    if side_name == "right" and abs(ox - (ix + iw)) <= 4 and min(iy + ih, oy + oh) - max(iy, oy) >= 24:
                        return True
                return False

            is_framed = bool(im_info.get("framed"))
            clipped_edges = im_info.get("clippedEdges") if isinstance(im_info.get("clippedEdges"), dict) else {}
            flip_x = bool(im_info.get("flipX"))
            flip_y = bool(im_info.get("flipY"))
            for side_name, is_floating, gap_px in (
                ("top", iy > 4, iy),
                ("bottom", iy + ih < height - 4, height - (iy + ih)),
                ("left", ix > 4, ix),
                ("right", ix + iw < width - 4, width - (ix + iw)),
            ):
                if not is_floating or _abuts_sibling(side_name) or clipped_edges.get(side_name):
                    continue
                src_side = side_name
                if flip_x and side_name in ("left", "right"):
                    src_side = "right" if side_name == "left" else "left"
                elif flip_y and side_name in ("top", "bottom"):
                    src_side = "bottom" if side_name == "top" else "top"
                run_px, run_ratio = edge_stats.get(src_side, (0, 0.0))
                pct = int(round(run_ratio * 100))
                if not is_framed and run_ratio >= 0.25 and run_px >= 64 and max(iw, ih) >= 160:
                    issues.append(
                        f"Slide {item['slide']}: floating-bleed-cutout — transparent <img> {cand_abs.name!r} has a "
                        f"hard clipped {side_name.upper()} edge ({pct}% opaque flush) floating {gap_px}px from the "
                        f"slide {side_name} edge; anchor it flush with `{side_name}: 0;` or re-extract unclipped."
                    )
                elif run_ratio >= 0.10 and run_px >= 24:
                    warnings.append(
                        f"Slide {item['slide']}: floating transparent <img> {cand_abs.name!r} touches its "
                        f"{side_name.upper()} edge ({pct}% opaque flush) — check visually if subject is clipped."
                    )

        vis_text_boxes = m.get("visibleTextBoxes") or []
        vis_cards = m.get("visualCards") or []
        contrast_blocks, contrast_warns = evaluate_rendered_text_contrast(
            Path(item["screenshot"]),
            vis_text_boxes,
            canvas_w=width,
            canvas_h=height,
        )
        item["contrast_issues"] = contrast_blocks
        item["contrast_warnings"] = contrast_warns
        for hit in contrast_blocks:
            issues.append(
                f"Slide {item['slide']}: low-contrast-text — {hit['text']!r} has {hit['contrast']:.2f}:1 "
                f"rendered contrast (text RGB {hit['text_rgb']} on bg RGB {hit['bg_rgb']} at ({hit['x']},{hit['y']})); "
                "fix text color or backdrop contrast."
            )
        for warn in contrast_warns:
            warnings.append(
                f"Slide {item['slide']}: borderline-contrast-text — {warn['text']!r} has {warn['contrast']:.2f}:1 "
                f"rendered contrast (text RGB {warn['text_rgb']} on bg RGB {warn['bg_rgb']})."
            )

        card_overflows = evaluate_text_card_containment(
            vis_text_boxes,
            vis_cards,
            canvas_w=width,
        )
        item["card_overflow_issues"] = card_overflows
        for ov in card_overflows:
            issues.append(
                f"Slide {item['slide']}: text-overflows-card — {ov['text']!r} overflows card {ov['card_id']} "
                f"(right=+{ov['overflow_right_px']}px, bottom=+{ov['overflow_bottom_px']}px); {ov['hint']}"
            )

    # Evaluate interactive viewport scaling & aspect-ratio check
    expected_aspect = float(width) / float(max(1, height))
    stage_rect = interactive_check.get("stageRect")
    slide_rect = interactive_check.get("slideRect")
    stage_off = interactive_check.get("stageOffset")
    slide_off = interactive_check.get("slideOffset")
    if not stage_rect:
        issues.append(
            f"stage-overflow: no visible stage element (.deck-stage / [data-stage] / main) found at {vp_w}x{vp_h}"
        )
    else:
        for label, r, off in (("stage", stage_rect, stage_off), ("slide", slide_rect, slide_off)):
            if not r:
                continue
            if r["left"] < -2 or r["top"] < -2 or r["right"] > vp_w + 2 or r["bottom"] > vp_h + 2:
                issues.append(
                    f"stage-overflow: interactive {vp_w}x{vp_h} {label} extends outside viewport "
                    f"(left={r['left']}, top={r['top']}, right={r['right']}, bottom={r['bottom']})"
                )
            elif r["width"] > vp_w + 2 or r["height"] > vp_h + 2:
                issues.append(
                    f"stage-overflow: interactive {vp_w}x{vp_h} {label} failed to scale down "
                    f"({r['width']}x{r['height']})"
                )
            if r["height"] > 0:
                ratio_err = abs((r["width"] / r["height"]) - expected_aspect)
                if ratio_err > 0.03:
                    issues.append(
                        f"stage-overflow: interactive {vp_w}x{vp_h} {label} aspect ratio distorted "
                        f"({r['width']}x{r['height']}, ratio={r['width'] / r['height']:.3f} != {expected_aspect:.3f})"
                    )
            if off and (off["width"] != width or off["height"] != height):
                # Allow outer <main> wrapper when inner slide itself is width x height
                if not (label == "stage" and interactive_check.get("matchedSelector") == "main" and slide_off == {"width": width, "height": height}):
                    issues.append(
                        f"stage-overflow: interactive {vp_w}x{vp_h} {label} logical size shrunk "
                        f"(offset={off['width']}x{off['height']} != {width}x{height})"
                    )
    if interactive_check.get("page_errors"):
        issues.append(f"interactive {vp_w}x{vp_h} page errors: {interactive_check['page_errors']}")

    warnings.extend(audit_html_glass_discipline(html_path))

    all_bg_risks: list[dict[str, Any]] = []
    for item in results:
        for risk in item.get("background_risks") or []:
            all_bg_risks.append(risk)
            ratio_txt = f"{risk['min_contrast']:.2f}:1<{risk['threshold']:.1f}:1" if risk.get("min_contrast") is not None else "人工复核"
            label_txt = risk.get("text") or risk.get("selector") or risk.get("role")
            warnings.append(
                f"Slide {risk['slide']}: background-region-risk ({risk['role']}) — {label_txt!r} "
                f"at {risk['bbox']} ({ratio_txt}); {risk['suggestion']}"
            )

    return {
        "ok": len(issues) == 0,
        "width": width,
        "height": height,
        "issues": issues,
        "warnings": warnings,
        "background_risks": all_bg_risks,
        "background_audit_stats": bg_audit_stats,
        "slides": results,
        "interactive_viewport_check": interactive_check,
    }


def audit_html_glass_discipline(html_path: Path) -> list[str]:
    """Apple 2026 HIG Liquid Glass 两层纪律轻检查：拦截单页玻璃面泛滥（>=3）或在正文表格上滥用玻璃。"""
    try:
        src = html_path.read_text(encoding="utf-8", errors="ignore")
    except OSError:
        return []
    if "data-yf-glass" not in src:
        return []
    warns: list[str] = []
    sections = re.findall(r"<section\b[^>]*class=[\"'][^\"']*\bslide\b[^>]*>[\s\S]*?</section>", src, re.I)
    for idx, sec in enumerate(sections, 1):
        glass_hits = re.findall(r"\bdata-yf-glass\s*=", sec, re.I)
        if len(glass_hits) >= 3:
            warns.append(
                f"Slide {idx}: liquid-glass-overuse — 检测到 {len(glass_hits)} 处 data-yf-glass，Apple HIG 要求液态玻璃仅限悬浮功能层/封面主卡，正文请改用实底 .unified-panel。"
            )
        if re.search(r"<[a-z0-9]+\b[^>]*\bdata-yf-glass\s*=[^>]*>[\s\S]*?<table\b", sec, re.I):
            warns.append(
                f"Slide {idx}: liquid-glass-on-table — 禁止在数据表格/密集正文容器上使用 data-yf-glass，请改用实底。"
            )
    return warns


def _infer_slide_count(spec_path: Path | None, html_path: Path | None, pptx_path: Path | None) -> int:
    if spec_path and spec_path.is_file():
        spec = json.loads(spec_path.read_text(encoding="utf-8"))
        n = len(spec.get("slides", []))
        if n > 0:
            return n
    if html_path and html_path.is_file():
        html_txt = html_path.read_text(encoding="utf-8", errors="ignore")
        by_sec_data = re.findall(r'<section\b[^>]*\bdata-slide\s*=\s*["\'](\d+)["\']', html_txt, flags=re.IGNORECASE)
        if by_sec_data:
            return len(by_sec_data)
        by_sec = re.findall(r'<section\b[^>]*class=["\'][^"\']*\bslide\b', html_txt, flags=re.IGNORECASE)
        if by_sec:
            return len(by_sec)
        by_data = set(re.findall(r'data-slide\s*=\s*["\'](\d+)["\']', html_txt))
        if by_data:
            return len(by_data)
    if pptx_path and pptx_path.is_file():
        try:
            from pptx import Presentation
            n = len(Presentation(str(pptx_path)).slides)
            if n > 0:
                return n
        except Exception:
            pass
    return 4


FIX_ANCHORS = {
    "background-mismatch", "headline-scale", "extra-text", "expensive-svg-filter", "residual-crop-text",
    "baked-reference-embed", "image-only-slide", "floating-bleed-cutout", "low-contrast-text",
    "text-overflows-card", "stage-overflow", "pptx-missing-image", "broken-images", "page-errors",
}


def describe_issues(report: dict) -> list[dict]:
    html = report.get("html", {})
    slides = {entry["slide"]: entry for entry in html.get("slides", [])}
    boxes: dict[tuple, list] = {}
    for number, entry in slides.items():
        for hit in entry.get("contrast_issues", []):
            boxes.setdefault((number, "low-contrast-text"), []).append(
                [hit["x"], hit["y"], hit["x"] + hit["w"], hit["y"] + hit["h"]]
            )
        for hit in entry.get("card_overflow_issues", []):
            boxes.setdefault((number, "text-overflows-card"), []).append(hit["bbox"])
        if bbox := entry.get("fidelity", {}).get("headline", {}).get("bbox"):
            boxes[(number, "headline-scale")] = [bbox]

    issues = []
    sections = (
        ("html", html.get("issues", [])),
        ("fidelity", report["fidelity_issues"]),
        ("pptx", report.get("pptx_audit", {}).get("issues", [])),
    )
    for section, messages in sections:
        for message in messages:
            page_match = re.match(r"^Slide\s+(\d+)\b", message)
            number = int(page_match[1]) if page_match else None
            label = re.search(r"\b([a-z][a-z-]+)\s+—", message) or re.match(r"^([a-z][a-z-]+):", message)
            code = label[1] if label else f"{section}-check"
            if not label and " broken images" in message:
                code = "broken-images"
            elif not label and "page errors" in message:
                code = "page-errors"
            elif not label and "viewport overflow" in message:
                code = "stage-overflow"
            pending = boxes.get((number, code))
            anchor = code if code in FIX_ANCHORS else "general"
            issue = {"code": code, "page": number, "section": section, "message": message,
                     "fix_ref": f"references/repair.md#{anchor}"}
            if pending:
                issue["bbox"] = pending.pop(0)
            issues.append(issue)
    return issues


def write_issue_crops(issues, report, refs, out_dir):
    screenshots = {entry["slide"]: Path(entry["screenshot"])
                   for entry in report.get("html", {}).get("slides", [])}
    width, height = report["canvas"]["width"], report["canvas"]["height"]
    for i, issue in enumerate(issues, 1):
        page = issue["page"]
        screenshot = screenshots.get(page)
        if not screenshot or "bbox" not in issue:
            continue
        x0, y0, x1, y1 = issue["bbox"]
        left, top = max(0, x0 - 24), max(0, y0 - 24)
        right, bottom = min(width, x1 + 24), min(height, y1 + 24)
        if right <= left or bottom <= top:
            continue
        reference = refs[page - 1] if 0 < page <= len(refs) else None
        chips = []
        for path in (reference, screenshot):
            if path is None or not path.is_file():
                continue
            with Image.open(path) as source:
                scale_x, scale_y = source.width / width, source.height / height
                crop = source.crop((math.floor(left * scale_x), math.floor(top * scale_y),
                                    math.ceil(right * scale_x), math.ceil(bottom * scale_y))).convert("RGB")
                crop.thumbnail(((512 - 4) // (2 if reference else 1), 512), Image.Resampling.LANCZOS)
                chips.append(crop)
        if not chips:
            continue
        sheet = Image.new("RGB", (sum(chip.width for chip in chips) + 4 * (len(chips) - 1),
                                  max(chip.height for chip in chips)), "#818181")
        offset = 0
        for chip in chips:
            sheet.paste(chip, (offset, 0))
            offset += chip.width + 4
        path = out_dir / "crops" / f"s{page}-{i:03d}.png"
        path.parent.mkdir(parents=True, exist_ok=True)
        sheet.save(path)
        issue["crop"] = str(path.resolve())


def main() -> int:
    _configure_utf8_stdio()
    parser = argparse.ArgumentParser(
        description="Verify HTML & PPTX visual/structural fidelity (works HTML-first or with deck-spec.json)."
    )
    parser.add_argument("--spec", type=Path, default=None, help="Optional path to deck-spec.json (auto-detects slide count when omitted)")
    parser.add_argument("--html", type=Path, default=None, help="Path to HTML entry (e.g. web/index.html)")
    parser.add_argument("--pptx", type=Path, default=None, help="Path to generated .pptx file")
    parser.add_argument("--ref-dir", type=Path, default=None, help="Optional reference images directory")
    parser.add_argument("--out-dir", type=Path, required=True, help="Output directory for shots & reports")
    parser.add_argument("--ratio", "--aspect-ratio", dest="ratio", type=str, default=None, help="Optional canvas aspect ratio (16:9, 3:4, 9:16, 1:1); auto-detected when omitted")
    parser.add_argument("--width", type=int, default=None, help="HTML capture width (default: auto-detected or 1920)")
    parser.add_argument("--height", type=int, default=None, help="HTML capture height (default: auto-detected or 1080)")
    parser.add_argument("--skip-pptx", action="store_true", help="Skip PPTX audit & LibreOffice/Keynote rendering for fast HTML verification (~3s)")
    parser.add_argument("--slides", type=str, default=None, help="Optional comma-separated 1-based slide numbers for fast incremental HTML verification (e.g. --slides 4 or --slides 2,4)")
    parser.add_argument("--no-render", action="store_true", help="Skip PPTX-to-PNG visual rendering (audit only)")
    parser.add_argument(
        "--render-backend",
        dest="render_backend",
        choices=("auto", "powerpoint", "wps", "libreoffice"),
        default="libreoffice",
        help="PPTX 导图渲染后端（auto 在 Windows 优先本机 PowerPoint/WPS COM，无则回退 LibreOffice）",
    )
    parser.add_argument("--json", action="store_true", help="Print full JSON report to stdout")
    parser.add_argument("--summary", action="store_true", help="输出精简 JSON，明细仍写入 audit-report.json")
    parser.add_argument("--crops", action="store_true", help="有边界框的阻断项附局部截图")
    args = parser.parse_args()

    if args.spec is not None and not args.spec.is_file():
        print(f"Error: spec file not found: {args.spec}", file=sys.stderr)
        return 2
    if not args.html and not args.pptx:
        print("Error: specify at least one of --html or --pptx", file=sys.stderr)
        return 2

    slide_count = _infer_slide_count(args.spec, args.html, args.pptx if not args.skip_pptx else None)
    target_slides: list[int] | None = None
    if args.slides:
        raw_tokens = [tok.strip() for tok in re.split(r"[,\s]+", args.slides) if tok.strip()]
        parsed_nums: list[int] = []
        for tok in raw_tokens:
            try:
                val = int(tok)
            except ValueError:
                print(f"Error: invalid slide number in --slides: {tok!r}", file=sys.stderr)
                return 2
            if 1 <= val <= slide_count:
                parsed_nums.append(val)
        target_slides = sorted(set(parsed_nums))
        if not target_slides:
            print(f"Error: --slides {args.slides!r} matched no slides in range 1..{slide_count}", file=sys.stderr)
            return 2
    out_dir = args.out_dir
    shots_dir = out_dir / "shots"
    out_dir.mkdir(parents=True, exist_ok=True)

    ref_dir = args.ref_dir
    if ref_dir is None and args.html is not None:
        inferred_root, _ = _infer_serve_root(args.html, args.spec)
        cand_ref_dir = inferred_root / "assets" / "reference"
        if cand_ref_dir.is_dir():
            ref_dir = cand_ref_dir
    ref_paths = find_reference_images(ref_dir, slide_count) if ref_dir else []
    cap_w, cap_h = _detect_verify_canvas_size(
        spec_path=args.spec,
        html_path=args.html,
        ref_paths=ref_paths,
        pptx_path=args.pptx if not args.skip_pptx else None,
        ratio=args.ratio,
        width=args.width,
        height=args.height,
    )

    report: dict[str, Any] = {
        "timestamp": time.strftime("%Y-%m-%d %H:%M:%S"),
        "spec": str(args.spec) if args.spec else None,
        "canvas": {"width": cap_w, "height": cap_h},
        "slide_count": slide_count,
        "skip_pptx": bool(args.skip_pptx),
    }
    all_ok = True
    html_paths: list[Path] = []
    pptx_paths: list[Path] = []
    fidelity_issues: list[str] = []

    prior_report: dict[str, Any] = {}
    prior_report_path = out_dir / "audit-report.json"
    if target_slides and prior_report_path.is_file():
        try:
            loaded_prior = json.loads(prior_report_path.read_text(encoding="utf-8"))
            if isinstance(loaded_prior, dict) and int(loaded_prior.get("slide_count") or 0) == slide_count:
                prior_covered: set[int] = set()
                if isinstance(loaded_prior.get("covered_slides"), list):
                    prior_covered = {int(n) for n in loaded_prior["covered_slides"] if isinstance(n, int)}
                else:
                    prev_html_obj = loaded_prior.get("html") if isinstance(loaded_prior.get("html"), dict) else {}
                    prior_covered = {
                        int(s["slide"])
                        for s in (prev_html_obj.get("slides") or [])
                        if isinstance(s, dict) and isinstance(s.get("slide"), int)
                    }
                untouched = set(range(1, slide_count + 1)) - set(target_slides)
                if untouched.issubset(prior_covered):
                    prior_report = loaded_prior
        except Exception:
            prior_report = {}

    # Never write a partial false-green audit-report.json when slide_count changed or untouched slides lack prior coverage
    if target_slides and not prior_report:
        target_slides = None

    if args.html:
        html_rep = capture_html_slides(
            args.html,
            slide_count=slide_count,
            out_dir=shots_dir,
            width=cap_w,
            height=cap_h,
            spec_path=args.spec,
            target_slides=target_slides,
        )
        html_paths = [Path(s["screenshot"]) for s in html_rep["slides"]]
        html_shot_by_num = {int(s["slide"]): Path(s["screenshot"]) for s in html_rep["slides"]}
        verified_indices = target_slides if target_slides else list(range(1, slide_count + 1))

        inferred_root, _ = _infer_serve_root(args.html, args.spec)
        if ref_paths or (inferred_root / "prompts").is_dir() or (inferred_root / "assets" / "prompts").is_dir():
            fid_rep = evaluate_deck_fidelity(
                slide_count=slide_count,
                ref_paths=ref_paths,
                html_shot_paths=html_shot_by_num,
                html_path=args.html,
                deck_dir=inferred_root,
                target_slides=target_slides,
            )
            fidelity_issues = fid_rep["fidelity_issues"]
            html_rep["fidelity_issues"] = fidelity_issues
            html_rep["fidelity_ok"] = fid_rep["ok"]
            fid_by_slide = {int(s_fid["slide"]): s_fid for s_fid in fid_rep["slides"]}
            for s_entry in html_rep["slides"]:
                s_fid = fid_by_slide.get(int(s_entry["slide"]))
                if s_fid is not None:
                    s_entry["fidelity_issues"] = s_fid["fidelity_issues"]
                    s_entry["fidelity"] = s_fid["metrics"]
            if fidelity_issues:
                html_rep["ok"] = False
        else:
            html_rep["fidelity_issues"] = []
            html_rep["fidelity_ok"] = True

        # Preserve prior blocking issues on untouched slides during incremental `--slides` verification
        if target_slides and prior_report:
            target_set = set(target_slides)
            prev_html = prior_report.get("html") if isinstance(prior_report.get("html"), dict) else {}
            carried_issues: list[str] = []
            for iss in (prev_html.get("issues") or []):
                if not isinstance(iss, str) or not iss.strip():
                    continue
                m_iss = re.match(r"^Slide\s+(\d+)\b", iss.strip())
                if m_iss and int(m_iss.group(1)) not in target_set:
                    carried_issues.append(iss)
            if carried_issues:
                html_rep["issues"] = carried_issues + list(html_rep.get("issues") or [])
                html_rep["ok"] = False
            carried_fid: list[str] = []
            for ferr in (prior_report.get("fidelity_issues") or []):
                if not isinstance(ferr, str) or not ferr.strip():
                    continue
                m_f = re.match(r"^Slide\s+(\d+)\b", ferr.strip())
                if m_f and int(m_f.group(1)) not in target_set:
                    carried_fid.append(ferr)
            if carried_fid:
                fidelity_issues = carried_fid + list(fidelity_issues)
                html_rep["fidelity_issues"] = fidelity_issues
                html_rep["fidelity_ok"] = False
                html_rep["ok"] = False

        if target_slides:
            report["verified_slides"] = verified_indices
        report["covered_slides"] = list(range(1, slide_count + 1))
        report["html"] = html_rep
        if not html_rep["ok"]:
            all_ok = False

        if ref_paths:
            pairs_ref_html = [
                (
                    ref_paths[s_idx - 1] if s_idx - 1 < len(ref_paths) else None,
                    f"S{s_idx} · Reference ({ref_paths[s_idx - 1].name if (s_idx - 1 < len(ref_paths) and ref_paths[s_idx - 1]) else 'missing'})",
                    html_shot_by_num.get(s_idx),
                    f"S{s_idx} · Restored HTML ({cap_w}x{cap_h})",
                )
                for s_idx in verified_indices
            ]
            sheet_ref_html = stitch_side_by_side(
                pairs_ref_html,
                out_dir / "compare-ref-vs-html.png",
                f"Visual Parity: Reference vs Restored HTML ({cap_w}x{cap_h})",
                canvas_width=cap_w,
                canvas_height=cap_h,
            )
            report["compare_ref_vs_html"] = str(sheet_ref_html)

    if args.pptx and not args.skip_pptx:
        audit = audit_pptx(args.pptx, args.spec, expected_width=cap_w, expected_height=cap_h)
        if "html" in report:
            parity_issues = check_html_pptx_image_parity(report.get("html"), audit)
            if parity_issues:
                audit.setdefault("issues", []).extend(parity_issues)
                audit["ok"] = False
        report["pptx_audit"] = audit
        if not audit.get("ok"):
            all_ok = False
        if args.pptx.is_file() and not args.no_render:
            render_res = render_pptx_to_pngs(args.pptx, shots_dir, render_backend=args.render_backend)
            report["pptx_render"] = render_res
            if render_res.get("ok") and len(render_res.get("images", [])) == slide_count:
                pptx_paths = [Path(p) for p in render_res["images"]]
                if html_paths:
                    pairs_html_pptx = [
                        (
                            html_shot_by_num.get(s_idx),
                            f"S{s_idx} · Restored HTML",
                            pptx_paths[s_idx - 1],
                            f"S{s_idx} · Rendered PPTX ({render_res['renderer']})",
                        )
                        for s_idx in verified_indices
                        if s_idx - 1 < len(pptx_paths)
                    ]
                    sheet_html_pptx = stitch_side_by_side(
                        pairs_html_pptx,
                        out_dir / "compare-html-vs-pptx.png",
                        "Visual Parity: Restored HTML vs Rendered PPTX",
                        canvas_width=cap_w,
                        canvas_height=cap_h,
                    )
                    report["compare_html_vs_pptx"] = str(sheet_html_pptx)
                elif ref_paths:
                    pairs_ref_pptx = [
                        (
                            ref_paths[i],
                            f"S{i + 1} · Reference ({ref_paths[i].name if ref_paths[i] else 'missing'})",
                            pptx_paths[i],
                            f"S{i + 1} · Rendered PPTX ({render_res['renderer']})",
                        )
                        for i in range(slide_count)
                    ]
                    sheet_ref_pptx = stitch_side_by_side(
                        pairs_ref_pptx,
                        out_dir / "compare-ref-vs-pptx.png",
                        "Visual Parity: Reference vs Rendered PPTX",
                        canvas_width=cap_w,
                        canvas_height=cap_h,
                    )
                    report["compare_ref_vs_pptx"] = str(sheet_ref_pptx)

    report["fidelity_issues"] = fidelity_issues
    report["fidelity_ok"] = len(fidelity_issues) == 0
    report["verification_ok"] = all_ok
    report["ok"] = all_ok
    details = describe_issues(report)
    if args.crops:
        write_issue_crops(details, report, ref_paths, out_dir)
    report["issue_details"] = details
    report_path = out_dir / "audit-report.json"
    report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    if args.summary:
        limit = 20
        summary = {"verification_ok": all_ok, "slide_count": slide_count,
                   "report": str(report_path.resolve()), "issue_count": len(details), "issues": details[:limit]}
        if len(details) > limit:
            summary["truncated"] = len(details) - limit
        print(json.dumps(summary, ensure_ascii=False, separators=(",", ":")))
    elif args.json:
        print(json.dumps(report, ensure_ascii=False, separators=(",", ":")))
    else:
        print(f"verify_deck: ok={all_ok} verification_ok={all_ok} slides={slide_count} report={report_path}")
        if not all_ok:
            for src_key in ("html", "pptx_audit"):
                for err in report.get(src_key, {}).get("issues", []):
                    print(f"  ISSUE: {err}", file=sys.stderr)
            for ferr in fidelity_issues:
                print(f"  FIDELITY_ISSUE: {ferr}", file=sys.stderr)
        for src_key in ("html", "pptx_audit"):
            for warn in report.get(src_key, {}).get("warnings", []):
                print(f"  WARNING: {warn}", file=sys.stderr)
    return 0 if all_ok else 1


if __name__ == "__main__":
    raise SystemExit(main())
