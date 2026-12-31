"""Native renderers. Never manipulate a user's active presentation on macOS."""
import platform
import shutil
import subprocess
import sys
import tempfile
import uuid
from pathlib import Path

if sys.platform == 'win32':
    from .ppt_live_com import (apply_live_com_ops, close_live_presentation,
                               get_live_selection, get_live_status,
                               open_live_presentation, render_deck_via_powerpoint)
else:
    def _windows_only(*args, **kwargs):
        raise RuntimeError("실시간 선택 및 COM 편집은 Windows에서 지원합니다. Mac에서는 prepare와 apply-ops를 사용하세요.")

    apply_live_com_ops = close_live_presentation = get_live_selection = open_live_presentation = _windows_only

    def get_live_status():
        return {"platform": platform.system(), "live_com": False,
                "powerpoint_installed": any((p / "Microsoft PowerPoint.app").exists()
                    for p in (Path("/Applications"), Path.home() / "Applications"))}

    def render_deck_via_powerpoint(pptx_path, out_dir, width_px=1920, slide_numbers=None, deck_info=None):
        import pypdfium2 as pdfium
        if not get_live_status()["powerpoint_installed"]:
            raise RuntimeError("PowerPoint 앱을 찾을 수 없습니다. 구조 검사에는 audit --structure-only를 사용하세요.")
        out = Path(out_dir).resolve()
        out.mkdir(parents=True, exist_ok=True)
        slides = []
        with tempfile.TemporaryDirectory(dir=out) as tmp:
            copy = Path(tmp) / (uuid.uuid4().hex + ".pptx")
            shutil.copyfile(pptx_path, copy)
            pdf = copy.with_suffix(".pdf")
            script = Path(__file__).with_name("render.applescript")
            result = subprocess.run(["/usr/bin/osascript", script, copy, pdf, copy.name],
                                    capture_output=True, text=True, timeout=180)
            if result.returncode or not pdf.is_file():
                raise RuntimeError("PowerPoint PDF 저장 실패. macOS 자동화 권한을 확인하세요. " + result.stderr)
            with pdfium.PdfDocument(str(pdf)) as doc:
                count = len(doc)
                if deck_info and count != deck_info["slide_count"]:
                    raise ValueError("PDF 페이지 수가 다릅니다. 숨김 슬라이드를 확인하세요.")
                for n in slide_numbers or range(1, count + 1):
                    page = doc[n - 1]
                    bitmap = page.render(scale=width_px / page.get_width())
                    img = bitmap.to_pil()
                    path = out / f"slide_{n:02d}.png"
                    img.save(path)
                    slides.append(dict(png_path=str(path), slide_number=n, width_px=img.width, height_px=img.height))
                    img.close()
                    bitmap.close()
                    page.close()
        return dict(source_path=str(pptx_path), out_dir=str(out), slide_count=count, slides=slides,
                    text_bounds=[], mode="PowerPoint Mac PDF")
