from __future__ import annotations

import math
import os
import shlex
import shutil
import subprocess
import threading
import time
import uuid
from concurrent.futures import ProcessPoolExecutor
from pathlib import Path
from typing import List, Optional, Sequence

import pymupdf

_CONVERSION_LOCK = threading.Lock()


class RenderError(RuntimeError):
    pass


class RenderBusy(RenderError):
    """Raised when the render queue is saturated; routes answer 429."""


# v0.3: every render dir keeps one PDF under this name for /export/pdf
EXPORT_PDF_NAME = "export.pdf"


def keep_pdf(out_dir: Path, pdf_path: Path) -> Path:
    """Move the freshly rendered PDF into out_dir under the export name.

    Renamed (not left as the soffice basename) so the wait-loop's *.pdf glob
    only ever sees fresh worker output; out_dir files are cleared at the start
    of each render, so stale copies can't accumulate."""
    target = out_dir / EXPORT_PDF_NAME
    os.replace(pdf_path, target)
    return target


_queue_slots = threading.BoundedSemaphore(max(1, int(os.getenv("RENDER_QUEUE_MAX", "4"))))
_queue_depth_lock = threading.Lock()
_queue_depth = 0


def _max_pages() -> int:
    try:
        return max(1, int(os.getenv("RENDER_MAX_PAGES", "500")))
    except (TypeError, ValueError):
        return 500


def _timeout_s() -> int:
    """Worker wait timeout; env-tunable so tests/ops can shorten it."""
    try:
        return max(1, int(os.getenv("RENDER_TIMEOUT_S", "180")))
    except (TypeError, ValueError):
        return 180


def _queue_dir() -> Path:
    """渲染队列目录：PPTMO_RENDER_QUEUE 覆盖；缺省随应用走（<backend>/data/render-queue）。

    与 render-worker.sh 的缺省值是同一条规则，所以部署到任何目录，后端与 worker 不用配置就能对上。"""
    raw = os.getenv("PPTMO_RENDER_QUEUE")
    if raw:
        return Path(raw)
    return Path(__file__).resolve().parent.parent / "data" / "render-queue"


def _worker_wait_s() -> int:
    """等 worker 认领的秒数。超过仍无人认领就视为没有 worker，回退为进程内直接调用 soffice。

    worker 每秒轮询一次，缺省 12 秒足够宽裕；设为 0 等于不等（仅在确定没有 worker 时使用）。"""
    try:
        return max(0, int(float(os.getenv("PPTMO_RENDER_WORKER_WAIT_S", "12"))))
    except (TypeError, ValueError):
        return 12


# worker 一接单就会在输出目录里建这两个东西（profile 目录 + 日志），后端据此判断"已被认领"，
# 而不必等 task 文件消失——旧版 worker 要到渲染结束才删 task 文件。
_WORKER_CLAIM_MARKERS = (".worker-profile", ".worker-log")


def _worker_claimed(out_dir: Path) -> bool:
    return any((out_dir / name).exists() for name in _WORKER_CLAIM_MARKERS)


def _soffice_path() -> Optional[str]:
    for cand in (
        os.getenv("PPTMO_SOFFICE"),
        shutil.which("soffice"),
        shutil.which("libreoffice"),
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    ):
        if cand and Path(cand).exists():
            return cand
    return None


def _convert_direct(pptx_path: Path, out_dir: Path, profile: Path) -> None:
    """进程内直接转换（v0.2.2 之前的路径），作为没有渲染 worker 时的回退。"""
    soffice = _soffice_path()
    if not soffice:
        raise RenderError(
            "没有渲染 worker 在运行，也找不到 LibreOffice（soffice）："
            "请安装 LibreOffice，或启动 scripts 里的 render-worker.sh"
        )
    profile.mkdir(parents=True, exist_ok=True)
    cmd = [
        soffice,
        "-env:UserInstallation=file://{}".format(profile),
        "--headless", "--norestore", "--nologo", "--nodefault",
        "--convert-to", "pdf",
        "--outdir", str(out_dir),
        str(pptx_path),
    ]
    try:
        subprocess.run(cmd, capture_output=True, timeout=_timeout_s(), check=False)
    except (subprocess.TimeoutExpired, OSError) as exc:
        raise RenderError("LibreOffice 转换失败：{}".format(type(exc).__name__)) from exc


# ---------- v0.6 #9：逐页并发光栅化（LibreOffice 整档转 PDF 后的 PNG 瓶颈） ----------

RASTER_WORKER_CAP = 4  # 进程数上限：再多会跟 LibreOffice/uvicorn 抢核


def raster_workers() -> int:
    """并发光栅化进程数：PPTMO_RASTER_WORKERS 覆盖，默认 min(上限, CPU)，非法/<=1 走串行。"""
    raw = os.getenv("PPTMO_RASTER_WORKERS")
    if raw is None:
        return max(1, min(RASTER_WORKER_CAP, os.cpu_count() or 1))
    try:
        return max(1, int(raw))
    except (TypeError, ValueError):
        return 1


def _page_chunks(page_count: int, chunks: int) -> List[range]:
    """把 1..page_count 均分成不超过 chunks 个连续段（每段进程内按页顺扫）。"""
    chunks = max(1, min(chunks, page_count))
    size = math.ceil(page_count / chunks)
    return [
        range(start + 1, min(start + size, page_count) + 1)
        for start in range(0, page_count, size)
    ]


def _rasterize_chunk(args) -> int:
    """子进程入口：独立打开 PDF，渲染分到的页（slide + thumb 成对），返回页数。"""
    pdf_path, out_dir, pages, scale, thumb_scale = args
    written = 0
    doc = pymupdf.open(pdf_path)
    try:
        for number in pages:
            page = doc[number - 1]
            page.get_pixmap(matrix=pymupdf.Matrix(scale, scale), alpha=False).save(
                Path(out_dir) / f"slide-{number:03d}.png"
            )
            page.get_pixmap(matrix=pymupdf.Matrix(thumb_scale, thumb_scale), alpha=False).save(
                Path(out_dir) / f"thumb-{number:03d}.png"
            )
            written += 1
    finally:
        doc.close()
    return written


def rasterize_pdf(
    pdf_path: Path, out_dir: Path, scale: float = 2.0, thumb_scale: Optional[float] = None
) -> int:
    """PDF → slide-NNN.png + thumb-NNN.png。多页且配置允许多进程时按页并发，
    进程池异常/产出不全时回退串行重跑（产出契约不变）。返回页数。"""
    if thumb_scale is None:
        thumb_scale = max(0.2, min(0.5, scale * 0.16))
    doc = pymupdf.open(pdf_path)
    try:
        page_count = doc.page_count
    finally:
        doc.close()

    workers = raster_workers()
    if workers > 1 and page_count >= 2:
        chunks = _page_chunks(page_count, workers)
        jobs = [(str(pdf_path), str(out_dir), chunk, scale, thumb_scale) for chunk in chunks]
        try:
            with ProcessPoolExecutor(max_workers=workers) as pool:
                written = sum(pool.map(_rasterize_chunk, jobs))
            if written == page_count and (out_dir / f"slide-{page_count:03d}.png").exists():
                return page_count
        except Exception:
            pass  # 受限环境（进程池起不来/被杀）→ 串行兜底，宁可慢不可挂

    doc = pymupdf.open(pdf_path)
    try:
        for index, page in enumerate(doc):
            page.get_pixmap(matrix=pymupdf.Matrix(scale, scale), alpha=False).save(
                out_dir / f"slide-{index + 1:03d}.png"
            )
            page.get_pixmap(matrix=pymupdf.Matrix(thumb_scale, thumb_scale), alpha=False).save(
                out_dir / f"thumb-{index + 1:03d}.png"
            )
    finally:
        doc.close()
    return page_count


def partial_marker(out_dir: Path) -> Path:
    """Marker written when a render degraded to stale pages (v0.3 E21)."""
    return Path(out_dir) / "_partial"


def _degrade_to_stale(out_dir: Path, stale_dir: Optional[Path]) -> Optional[int]:
    """Timeout fallback (E21): reuse the previous version's page images.

    Returns the page count restored, or None when no stale pages exist (the
    caller then keeps the hard-fail behaviour)."""
    if not stale_dir:
        return None
    pages = sorted(Path(stale_dir).glob("slide-*.png"))
    if not pages:
        return None
    out_dir.mkdir(parents=True, exist_ok=True)
    for page in pages:
        shutil.copy2(page, out_dir / page.name)
        thumb = page.with_name(page.name.replace("slide-", "thumb-", 1))
        if thumb.exists():
            shutil.copy2(thumb, out_dir / thumb.name)
    partial_marker(out_dir).write_text("stale", encoding="utf-8")
    return len(pages)


THUMB_SCALE = 0.32


def ensure_thumbs(out_dir: Path) -> int:
    """补齐缺失的缩略图（预热/自愈）：优先从 export.pdf 重出小图，
    PDF 不可用时回退复制整页 PNG（体积换可用性）。返回补齐数量。"""
    out_dir = Path(out_dir)
    if not out_dir.exists():
        return 0
    slides = sorted(out_dir.glob("slide-*.png"))
    if not slides:
        return 0
    missing = [
        (index, slide)
        for index, slide in enumerate(slides, start=1)
        if not (out_dir / f"thumb-{index:03d}.png").exists()
    ]
    if not missing:
        return 0
    pdf_path = out_dir / EXPORT_PDF_NAME
    doc = None
    if pdf_path.exists():
        try:
            doc = pymupdf.open(pdf_path)
        except Exception:
            doc = None
    filled = 0
    for index, slide in missing:
        thumb_file = out_dir / f"thumb-{index:03d}.png"
        wrote = False
        if doc is not None and index <= doc.page_count:
            try:
                pix = doc[index - 1].get_pixmap(
                    matrix=pymupdf.Matrix(THUMB_SCALE, THUMB_SCALE), alpha=False
                )
                pix.save(thumb_file)
                wrote = True
            except Exception:
                wrote = False
        if not wrote:
            try:
                shutil.copy2(slide, thumb_file)
                wrote = True
            except OSError:
                wrote = False
        if wrote:
            filled += 1
    if doc is not None:
        doc.close()
    return filled


def render_pptx(
    pptx_path: Path, out_dir: Path, scale: float = 2.0, stale_dir: Optional[Path] = None
) -> int:
    global _queue_depth
    # bound the wait queue: without this, a burst of requests queues behind a
    # 180s conversion and head-of-line blocks every mutation endpoint
    if not _queue_slots.acquire(blocking=False):
        raise RenderBusy("render queue is full")
    with _queue_depth_lock:
        _queue_depth += 1
    try:
        return _render_pptx_locked(pptx_path, out_dir, scale, stale_dir=stale_dir)
    finally:
        with _queue_depth_lock:
            _queue_depth -= 1
        _queue_slots.release()


def _render_pptx_locked(
    pptx_path: Path, out_dir: Path, scale: float = 2.0, stale_dir: Optional[Path] = None
) -> int:
    out_dir.mkdir(parents=True, exist_ok=True)
    for item in out_dir.iterdir():
        if item.is_file():
            item.unlink()
        elif item.name in _WORKER_CLAIM_MARKERS:
            # 上一轮渲染留下的认领标记；不清掉会被误判为"worker 已接单"
            shutil.rmtree(item, ignore_errors=True)

    profile = out_dir / f"_lo-profile-{uuid.uuid4().hex}"
    profile.mkdir(parents=True, exist_ok=True)

    # ── 队列模式（v0.2.2）：转换交给 launchd 常驻 worker（Aqua 会话直接子进程）执行。
    # uvicorn(launchd) 直接 spawn 的 soffice 在 launchd 会话链里会丢全部 CJK 字形
    # （只剩 ASCII），而 launchd 直接派生的 bash worker 渲染正常（实测对照）。
    # v0.7：一定时间内没有 worker 认领就回退为进程内直接转换，纯 setup.sh 部署也能出预览。
    queue_dir = _queue_dir()
    queue_dir.mkdir(parents=True, exist_ok=True)
    task_id = f"{uuid.uuid4().hex}"
    task_file = queue_dir / f"{task_id}.task"
    done_file = task_file.with_suffix(".task.done")
    task_file.write_text(f"{pptx_path}\t{out_dir}\t{scale}\n")

    deadline = time.monotonic() + _timeout_s()
    claim_deadline = time.monotonic() + _worker_wait_s()
    worker_failed = None
    direct = False
    while time.monotonic() < deadline:
        if done_file.exists():
            marker = done_file.read_text().strip()
            if marker.startswith("fail"):
                worker_failed = marker
            break
        if not task_file.exists() and any(out_dir.glob("*.pdf")):
            break  # 已被认领且产出就绪
        if (
            not direct
            and time.monotonic() >= claim_deadline
            and task_file.exists()
            and not _worker_claimed(out_dir)
        ):
            # 没有 worker 认领：收回任务，改为进程内直接转换。
            # unlink 失败说明 worker 恰在此刻接单，那就继续等它。
            try:
                task_file.unlink()
            except FileNotFoundError:
                claim_deadline = deadline
            else:
                direct = True
                _convert_direct(pptx_path, out_dir, profile)
                break
        time.sleep(0.5)
    if worker_failed:
        raise RenderError(f"render worker failed: {worker_failed}")
    if time.monotonic() >= deadline and not any(out_dir.glob("*.pdf")):
        task_file.unlink(missing_ok=True)
        # E21 超时降级：上一版页图仍可用时不整单失败，返回已生成的页并标记部分渲染
        degraded = _degrade_to_stale(out_dir, stale_dir)
        if degraded is not None:
            return degraded
        raise RenderError("render worker timed out")

    pdfs = sorted(out_dir.glob("*.pdf"))
    if not pdfs:
        raise RenderError("no PDF produced" if direct else "render worker produced no PDF")

    pdf_path = pdfs[0]
    try:
        doc = pymupdf.open(pdf_path)
        page_count = doc.page_count
        doc.close()
        if page_count > _max_pages():
            raise RenderError(
                f"document has {page_count} pages, above the render cap of {_max_pages()}"
            )
        rasterize_pdf(pdf_path, out_dir, scale=scale)
    finally:
        try:
            keep_pdf(out_dir, pdf_path)
        except OSError:
            pass
        shutil.rmtree(profile, ignore_errors=True)

    return page_count
