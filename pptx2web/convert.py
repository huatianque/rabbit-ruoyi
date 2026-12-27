#!/usr/bin/env python3
"""PPTX -> 网页版课件播放器（LibreOffice + Poppler 渲染管线）

在没有 Windows / PowerPoint / iSpring 的 Linux 环境里，产出与 iSpring
"仅幻灯片 HTML5 输出" 形态相近的成品：一套静态资源 + 一个自包含播放器，
可双击打开，也可放进 iframe 或打包成 SCORM 1.2 课程包。

用法:
    python3 convert.py 课件.pptx
    python3 convert.py 课件.pptx -o dist --dpi 160 --scorm
"""

from __future__ import annotations

import argparse
import json
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
TEMPLATE = HERE / "template.html"


def sh(cmd: list[str], cwd: Path | None = None) -> subprocess.CompletedProcess:
    return subprocess.run(cmd, cwd=cwd, capture_output=True, text=True)


def pptx_to_pdf(src: Path, workdir: Path) -> Path:
    profile = (workdir / "lo_profile").as_uri()
    r = sh([
        "soffice", "--headless", "--norestore",
        f"-env:UserInstallation={profile}",
        "--convert-to", "pdf", "--outdir", str(workdir), str(src),
    ])
    pdf = workdir / f"{src.stem}.pdf"
    if not pdf.exists():
        sys.exit(f"LibreOffice 转换失败:\n{r.stdout}\n{r.stderr}")
    return pdf


def pdf_to_images(pdf: Path, outdir: Path, dpi: int) -> list[str]:
    outdir.mkdir(parents=True, exist_ok=True)
    r = sh(["pdftoppm", "-png", "-r", str(dpi), str(pdf), str(outdir / "raw")])
    if r.returncode != 0:
        sys.exit(f"pdftoppm 失败:\n{r.stderr}")

    raw = sorted(outdir.glob("raw-*.png"))
    if not raw:
        sys.exit("未生成任何幻灯片图片，PDF 可能为空")

    names: list[str] = []
    for i, f in enumerate(raw, 1):
        webp = outdir / f"slide-{i:03d}.webp"
        if sh(["convert", str(f), "-quality", "82", str(webp)]).returncode == 0:
            target = webp
            f.unlink()
        else:
            target = outdir / f"slide-{i:03d}.png"
            f.rename(target)
        names.append(f"slides/{target.name}")
    return names


def read_notes(src: Path) -> list[str]:
    """抽取备注页文本，用作播放器的讲稿面板。"""
    try:
        from pptx import Presentation
    except ImportError:
        return []
    try:
        prs = Presentation(str(src))
    except Exception:
        return []

    notes: list[str] = []
    for slide in prs.slides:
        text = ""
        if slide.has_notes_slide:
            frame = slide.notes_slide.notes_text_frame
            if frame is not None:
                text = frame.text.strip()
        notes.append(text)
    return notes


SCORM_MANIFEST = """<?xml version="1.0" encoding="UTF-8"?>
<manifest identifier="pptx2web_{ident}" version="1.2"
          xmlns="http://www.imsproject.org/xsd/imscp_rootv1p1p2"
          xmlns:adlcp="http://www.adlnet.org/xsd/adlcp_rootv1p2">
  <metadata>
    <schema>ADL SCORM</schema>
    <schemaversion>1.2</schemaversion>
  </metadata>
  <organizations default="ORG-1">
    <organization identifier="ORG-1">
      <title>{title}</title>
      <item identifier="ITEM-1" identifierref="RES-1">
        <title>{title}</title>
      </item>
    </organization>
  </organizations>
  <resources>
    <resource identifier="RES-1" type="webcontent" adlcp:scormtype="sco" href="index.html">
      <file href="index.html"/>
    </resource>
  </resources>
</manifest>
"""


def build_html(outdir: Path, title: str, slides: list[str], notes: list[str]) -> None:
    if not TEMPLATE.exists():
        sys.exit(f"缺少播放器模板: {TEMPLATE}")

    notes = (notes + [""] * len(slides))[: len(slides)]
    data = {
        "title": title,
        "slides": [{"img": img, "notes": note} for img, note in zip(slides, notes)],
    }
    html = TEMPLATE.read_text(encoding="utf-8")
    html = html.replace("__TITLE__", title.replace("<", "&lt;"))
    payload = json.dumps(data, ensure_ascii=False).replace("</", "<\\/")
    html = html.replace("__DATA__", payload)
    (outdir / "index.html").write_text(html, encoding="utf-8")


def main() -> None:
    ap = argparse.ArgumentParser(description="PPTX 转网页版课件播放器")
    ap.add_argument("pptx")
    ap.add_argument("-o", "--out", help="输出目录，默认 <文件名>_web")
    ap.add_argument("--dpi", type=int, default=150, help="幻灯片渲染分辨率，默认 150")
    ap.add_argument("--title", help="课程标题，默认取文件名")
    ap.add_argument("--scorm", action="store_true", help="额外生成 SCORM 1.2 清单")
    args = ap.parse_args()

    src = Path(args.pptx).expanduser().resolve()
    if not src.exists():
        sys.exit(f"文件不存在: {src}")
    if src.suffix.lower() not in {".ppt", ".pptx", ".odp"}:
        sys.exit("仅支持 .ppt / .pptx / .odp")

    outdir = Path(args.out).expanduser().resolve() if args.out else src.with_name(f"{src.stem}_web")
    slides_dir = outdir / "slides"
    if slides_dir.exists():
        shutil.rmtree(slides_dir)
    outdir.mkdir(parents=True, exist_ok=True)

    title = args.title or src.stem
    print(f"[1/3] 渲染 PDF: {src.name}")
    with tempfile.TemporaryDirectory() as tmp:
        pdf = pptx_to_pdf(src, Path(tmp))
        print(f"[2/3] 拆分图片 (dpi={args.dpi})")
        slides = pdf_to_images(pdf, slides_dir, args.dpi)

    print(f"[3/3] 生成播放器: {len(slides)} 页")
    build_html(outdir, title, slides, read_notes(src))

    if args.scorm:
        ident = "".join(c if c.isalnum() else "_" for c in src.stem)[:40]
        (outdir / "imsmanifest.xml").write_text(
            SCORM_MANIFEST.format(ident=ident, title=title), encoding="utf-8"
        )
        print("      已写入 imsmanifest.xml (SCORM 1.2)")

    size_mb = sum(f.stat().st_size for f in outdir.rglob("*") if f.is_file()) / 1048576
    print(f"\n完成: {outdir}  ({size_mb:.1f} MB)")
    print(f"直接打开: file://{outdir / 'index.html'}")
    print(f"本地预览: cd {outdir} && python3 -m http.server 8080")


if __name__ == "__main__":
    main()
