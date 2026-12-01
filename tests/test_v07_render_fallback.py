"""v0.7 渲染回退：队列目录缺省随应用走；没有 render worker 时进程内直接调用 soffice；
worker 已认领则绝不回退（避免同一目录被两个 soffice 同时写）。"""
from __future__ import annotations

import shlex
import stat
import threading
import time
from pathlib import Path

import pymupdf
import pytest

from services import render as render_mod


def _two_page_pdf(path: Path) -> None:
    doc = pymupdf.open()
    for _ in range(2):
        doc.new_page(width=320, height=180)
    doc.save(str(path))
    doc.close()


def _fake_soffice(tmp_path: Path, pdf: Path, sentinel: Path) -> Path:
    """假装的 soffice：认 --outdir 和输入文件，把预制 PDF 拷成 <stem>.pdf，并留下 sentinel 证明被调用过。"""
    script = tmp_path / "soffice.sh"
    script.write_text(
        "#!/bin/bash\n"
        "out=\"\"; prev=\"\"\n"
        "for a in \"$@\"; do\n"
        "  if [ \"$prev\" = \"--outdir\" ]; then out=\"$a\"; fi\n"
        "  prev=\"$a\"\n"
        "done\n"
        "in=\"${@: -1}\"\n"
        "touch " + shlex.quote(str(sentinel)) + "\n"
        "cp " + shlex.quote(str(pdf)) + " \"$out/$(basename \"$in\" .pptx).pdf\"\n",
    )
    script.chmod(script.stat().st_mode | stat.S_IXUSR)
    return script


@pytest.fixture()
def queue(tmp_path, monkeypatch):
    q = tmp_path / "queue"
    monkeypatch.setenv("PPTMO_RENDER_QUEUE", str(q))
    monkeypatch.setenv("PPTMO_RENDER_WORKER_WAIT_S", "1")
    monkeypatch.setenv("RENDER_TIMEOUT_S", "30")
    monkeypatch.setenv("PPTMO_RASTER_WORKERS", "1")
    return q


class TestQueueDir:
    def test_default_follows_the_app_not_a_hard_coded_user(self, monkeypatch):
        monkeypatch.delenv("PPTMO_RENDER_QUEUE", raising=False)
        expected = Path(render_mod.__file__).resolve().parent.parent / "data" / "render-queue"
        assert render_mod._queue_dir() == expected
        assert "/Users/" not in str(expected) or expected.name == "render-queue"

    def test_env_override_wins(self, monkeypatch, tmp_path):
        monkeypatch.setenv("PPTMO_RENDER_QUEUE", str(tmp_path / "elsewhere"))
        assert render_mod._queue_dir() == tmp_path / "elsewhere"


class TestDirectFallback:
    def test_no_worker_falls_back_to_direct_soffice(self, demo_pptx, tmp_path, queue, monkeypatch):
        pdf = tmp_path / "ready.pdf"
        _two_page_pdf(pdf)
        sentinel = tmp_path / "soffice-was-called"
        monkeypatch.setenv("PPTMO_SOFFICE", str(_fake_soffice(tmp_path, pdf, sentinel)))
        out_dir = tmp_path / "render" / "v0"

        assert render_mod.render_pptx(demo_pptx, out_dir, scale=1.0) == 2

        assert sentinel.exists(), "no worker claimed, so soffice must have been called directly"
        assert (out_dir / "slide-001.png").exists() and (out_dir / "slide-002.png").exists()
        assert (out_dir / "slide-003.png").exists() is False
        assert (out_dir / render_mod.EXPORT_PDF_NAME).exists()
        assert not list(queue.glob("*.task")), "the unclaimed task must be taken back"

    def test_no_worker_and_no_soffice_explains_both_options(self, demo_pptx, tmp_path, queue, monkeypatch):
        monkeypatch.setattr(render_mod, "_soffice_path", lambda: None)
        with pytest.raises(render_mod.RenderError, match="LibreOffice"):
            render_mod.render_pptx(demo_pptx, tmp_path / "render" / "v0", scale=1.0)

    def test_direct_soffice_that_produces_nothing_is_an_error(self, demo_pptx, tmp_path, queue, monkeypatch):
        pdf = tmp_path / "ready.pdf"
        _two_page_pdf(pdf)
        # soffice 被调用但不产出 PDF（模拟转换失败）
        lazy = tmp_path / "lazy-soffice.sh"
        lazy.write_text("#!/bin/bash\nexit 1\n")
        lazy.chmod(lazy.stat().st_mode | stat.S_IXUSR)
        monkeypatch.setenv("PPTMO_SOFFICE", str(lazy))
        with pytest.raises(render_mod.RenderError, match="no PDF produced"):
            render_mod.render_pptx(demo_pptx, tmp_path / "render" / "v0", scale=1.0)


class TestWorkerWins:
    def test_claimed_task_never_falls_back(self, demo_pptx, tmp_path, queue, monkeypatch):
        """模拟 worker（含旧行为：渲染期间不删 task 文件，只在接单时建 .worker-profile）。"""
        pdf = tmp_path / "ready.pdf"
        _two_page_pdf(pdf)
        sentinel = tmp_path / "soffice-was-called"
        monkeypatch.setenv("PPTMO_SOFFICE", str(_fake_soffice(tmp_path, pdf, sentinel)))
        out_dir = tmp_path / "render" / "v0"

        def fake_worker():
            deadline = time.monotonic() + 10
            while time.monotonic() < deadline:
                tasks = list(queue.glob("*.task"))
                if tasks:
                    task = tasks[0]
                    _pptx, target, _scale = task.read_text().strip().split("\t")
                    (Path(target) / ".worker-profile").mkdir(parents=True, exist_ok=True)
                    (Path(target) / "deck.pdf").write_bytes(pdf.read_bytes())
                    task.with_suffix(".task.done").write_text("ok\n")
                    return
                time.sleep(0.05)

        worker = threading.Thread(target=fake_worker, daemon=True)
        worker.start()
        assert render_mod.render_pptx(demo_pptx, out_dir, scale=1.0) == 2
        worker.join(timeout=5)

        assert not sentinel.exists(), "a worker claimed the task, so the direct fallback must not run"
        assert (out_dir / "slide-001.png").exists()
