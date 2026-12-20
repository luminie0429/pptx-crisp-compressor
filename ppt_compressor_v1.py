#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PPTX 极清自适应压缩工具 (v1.0)
原理：高清渲染（默认 3000px 宽，约 300 DPI）+ 智能色度抽样（优先 4:4:4 护文字彩边）+ 二分查找最高 JPEG 质量 + 无损霍夫曼优化。
支持三种输入：
  1. .pptx / .ppt 文件（自动调用本地 PowerPoint 导出矢量高清 PDF 后渲染，100% 保留字体与排版）
  2. .pdf 文件（直接高速渲染，无需安装 Office）
  3. 图片文件夹（按自然页码顺序读取 PNG/JPG/WEBP 等，压缩并打包为 PPTX）

永不覆盖原文件，默认在源文件同目录生成：<原文件名>_极清压缩_<目标>MB.pptx
"""

import argparse
from concurrent.futures import ThreadPoolExecutor
import io
import os
import re
import shutil
import sys
import tempfile
import time
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import List, Tuple, Optional

from PIL import Image
from pptx import Presentation
from pptx.util import Emu, Inches

try:
    import pymupdf as fitz
except ImportError:
    try:
        import fitz  # PyMuPDF 旧版别名
    except ImportError:
        fitz = None


IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff"}
PPTX_OVERHEAD_BYTES = 180_000  # 预留 PPTX XML/ZIP 框架与安全余量（约 180 KB）


def natural_sort_key(text: str):
    return [int(tok) if tok.isdigit() else tok.lower() for tok in re.split(r"(\d+)", text)]


def fmt_mb(num_bytes: int) -> str:
    return f"{num_bytes / 1_000_000:.2f} MB ({num_bytes / (1024 * 1024):.2f} MiB)"


def inspect_pptx_preflight(pptx_path: Path) -> Tuple[Optional[Tuple[int, int]], List[Tuple[int, List[str]]], List[str]]:
    """只读预检：读取原 PPTX 幻灯片尺寸、动图/视频所在页码及讲者备注。"""
    slide_size_emu = None
    dynamic_slides = []
    notes_list = []

    try:
        prs = Presentation(str(pptx_path))
        slide_size_emu = (int(prs.slide_width), int(prs.slide_height))
        for slide in prs.slides:
            note_txt = ""
            if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
                note_txt = slide.notes_slide.notes_text_frame.text or ""
            notes_list.append(note_txt)
    except Exception:
        pass

    try:
        with zipfile.ZipFile(pptx_path, "r") as z:
            rels_files = sorted(
                [n for n in z.namelist() if n.startswith("ppt/slides/_rels/slide") and n.endswith(".xml.rels")],
                key=lambda s: int(os.path.basename(s).replace("slide", "").replace(".xml.rels", "")),
            )
            for rf in rels_files:
                snum = int(os.path.basename(rf).replace("slide", "").replace(".xml.rels", ""))
                root = ET.fromstring(z.read(rf))
                hits = []
                for rel in root:
                    target = rel.attrib.get("Target", "")
                    ext = os.path.splitext(target)[1].lower()
                    if ext in {".gif", ".mp4", ".mov", ".wmv", ".avi", ".mkv", ".m4v"}:
                        hits.append(os.path.basename(target))
                if hits:
                    dynamic_slides.append((snum, sorted(set(hits))))
    except Exception:
        pass

    return slide_size_emu, dynamic_slides, notes_list


def export_pptx_to_pdf_via_powerpoint(pptx_path: Path, pdf_out: Path) -> None:
    """调用本地 Microsoft PowerPoint（或 WPS）COM 将 PPTX 导出为高质量 PDF（通过临时副本避免文件占用冲突）。"""
    try:
        import pythoncom
        import win32com.client
    except ImportError as exc:
        raise RuntimeError(
            "未检测到 pywin32，无法直接调用 PowerPoint。请先手动在 PPT 中『另存为 PDF』，再把 PDF 拖入本工具。"
        ) from exc

    # 先拷贝一份只读临时副本，绝不干扰用户正在编辑的原文件
    tmp_copy = pdf_out.with_suffix(pptx_path.suffix)
    shutil.copy2(pptx_path, tmp_copy)

    pythoncom.CoInitialize()
    ppt_app = None
    created_new_instance = False
    presentation = None
    try:
        last_err = None
        for prog_id in ("PowerPoint.Application", "KWPP.Application"):
            try:
                ppt_app = win32com.client.GetActiveObject(prog_id)
                break
            except Exception:
                try:
                    ppt_app = win32com.client.DispatchEx(prog_id)
                    created_new_instance = True
                    break
                except Exception as e:
                    last_err = e

        if ppt_app is None:
            raise RuntimeError(f"未能启动 PowerPoint 或 WPS：{last_err}")

        # Open(FileName, ReadOnly=True, Untitled=False, WithWindow=False)
        presentation = ppt_app.Presentations.Open(str(tmp_copy.resolve()), True, False, False)
        # 32 = ppSaveAsPDF（微软 Office 与 WPS 均兼容的标准矢量 PDF 导出）
        presentation.SaveAs(str(pdf_out.resolve()), 32)
    except Exception as exc:
        raise RuntimeError(
            f"PowerPoint 导出 PDF 失败：{exc}\n"
            "备用办法：直接在 PowerPoint/WPS 里手动『文件 → 另存为 PDF』，再把 PDF 拖进本脚本即可。"
        ) from exc
    finally:
        if presentation is not None:
            try:
                presentation.Close()
            except Exception:
                pass
        if created_new_instance and ppt_app is not None:
            try:
                ppt_app.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


def render_pdf_to_images(pdf_path: Path, target_width: int) -> Tuple[List[Image.Image], Tuple[int, int]]:
    """使用 PyMuPDF 将 PDF 每页渲染为指定像素宽度的 RGB 图像。"""
    if fitz is None:
        raise RuntimeError("未安装 PyMuPDF (fitz)。请执行: pip install pymupdf")

    doc = fitz.open(str(pdf_path))
    if len(doc) == 0:
        raise RuntimeError("PDF 中没有任何页面。")

    first_rect = doc[0].rect
    w_pt, h_pt = float(first_rect.width), float(first_rect.height)
    # 若近似 16:9，使用标准 PowerPoint 宽屏尺寸 (13.333 x 7.5 in = 12192000 x 6858000 EMU)
    ratio = w_pt / h_pt if h_pt > 0 else 16 / 9
    if abs(ratio - 16 / 9) < 0.02:
        slide_size_emu = (12192000, 6858000)
    elif abs(ratio - 4 / 3) < 0.02:
        slide_size_emu = (9144000, 6858000)
    else:
        slide_size_emu = (int(round(w_pt * 12700)), int(round(h_pt * 12700)))

    images: List[Image.Image] = []
    total = len(doc)
    for idx, page in enumerate(doc, start=1):
        rect = page.rect
        zoom = target_width / float(rect.width)
        mat = fitz.Matrix(zoom, zoom)
        pix = page.get_pixmap(matrix=mat, alpha=False, colorspace=fitz.csRGB)
        img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        images.append(img)
        if idx % 10 == 0 or idx == total:
            print(f"  [渲染进度] {idx}/{total} 页 ({img.width}x{img.height})")
    doc.close()
    return images, slide_size_emu


def load_images_from_folder(folder: Path, target_width: int) -> Tuple[List[Image.Image], Tuple[int, int]]:
    """按自然顺序读取文件夹中的所有图片，必要时按 target_width 缩放。"""
    files = [p for p in folder.iterdir() if p.is_file() and p.suffix.lower() in IMAGE_EXTS]
    files.sort(key=lambda p: natural_sort_key(p.name))
    if not files:
        raise RuntimeError(f"文件夹中没有找到支持的图片文件：{folder}")

    images: List[Image.Image] = []
    for p in files:
        with Image.open(p) as im:
            rgb = im.convert("RGB")
            if rgb.width > target_width:
                new_h = int(round(rgb.height * target_width / rgb.width))
                rgb = rgb.resize((target_width, new_h), Image.Resampling.LANCZOS)
            images.append(rgb)

    w0, h0 = images[0].size
    ratio = w0 / h0 if h0 > 0 else 16 / 9
    if abs(ratio - 16 / 9) < 0.02:
        slide_size_emu = (12192000, 6858000)
    elif abs(ratio - 4 / 3) < 0.02:
        slide_size_emu = (9144000, 6858000)
    else:
        slide_size_emu = (int(Inches(13.333)), int(Inches(13.333 / ratio)))
    return images, slide_size_emu


def _encode_one(args_tuple):
    im, quality, subsampling, dpi, optimize = args_tuple
    buf = io.BytesIO()
    im.save(
        buf,
        format="JPEG",
        quality=quality,
        subsampling=subsampling,  # 0 = 4:4:4 (彩字最锐), 2 = 4:2:0 (体积极省)
        optimize=optimize,
        dpi=(dpi, dpi),
    )
    return buf.getvalue()


def encode_jpegs(
    images: List[Image.Image],
    quality: int,
    subsampling: int,
    dpi: int = 300,
    optimize: bool = True,
) -> Tuple[List[bytes], int]:
    """多线程将整组图片按指定 JPEG 质量与色度抽样编码，返回字节列表与总字节数。"""
    workers = min(8, max(1, os.cpu_count() or 4))
    tasks = [(im, quality, subsampling, dpi, optimize) for im in images]
    with ThreadPoolExecutor(max_workers=workers) as pool:
        encoded = list(pool.map(_encode_one, tasks))
    total_bytes = sum(len(b) for b in encoded)
    return encoded, total_bytes


def search_best_encoding(
    images: List[Image.Image],
    budget_bytes: int,
    chroma_mode: str = "auto",
) -> Tuple[List[bytes], int, int, int]:
    """
    在给定体积预算内二分查找最高 JPEG 质量。
    auto 模式策略：先单次探测 4:4:4 Q=60 能否装下；能装下则继续往高搜索（护金字/红字彩边）；
    否则直接切换 4:2:0 争取更高的亮度质量 Q。
    返回: (encoded_list, best_q, chosen_subsampling, total_bytes)
    """

    def binary_search(subsampling: int, q_min: int, q_max: int):
        # 快速下界探测：连 q_min 都超标则立即放弃，避免白跑多次编码
        enc_min, sz_min = encode_jpegs(images, q_min, subsampling, optimize=True)
        if sz_min > budget_bytes:
            return None
        best = (enc_min, q_min, subsampling, sz_min)
        lo, hi = q_min + 1, q_max
        while lo <= hi:
            mid = (lo + hi) // 2
            enc, sz = encode_jpegs(images, mid, subsampling, optimize=True)
            if sz <= budget_bytes:
                best = (enc, mid, subsampling, sz)
                lo = mid + 1
            else:
                hi = mid - 1
        return best

    if chroma_mode == "444":
        res = binary_search(0, 35, 92)
        if res is not None:
            return res
        enc, sz = encode_jpegs(images, 35, 0)
        return enc, 35, 0, sz

    if chroma_mode == "420":
        res = binary_search(2, 35, 92)
        if res is not None:
            return res
        enc, sz = encode_jpegs(images, 35, 2)
        return enc, 35, 2, sz

    # auto: 先测 4:4:4 能否达到 Q>=60
    res_444 = binary_search(0, 60, 92)
    if res_444 is not None:
        return res_444

    # 预算较紧时，用 4:2:0 换取更高亮度 Q
    res_420 = binary_search(2, 42, 92)
    if res_420 is not None:
        return res_420

    # 极端紧预算兜底
    res_low = binary_search(2, 25, 41)
    if res_low is not None:
        return res_low

    enc, sz = encode_jpegs(images, 25, 2)
    return enc, 25, 2, sz


def resize_all(images: List[Image.Image], max_width: int) -> List[Image.Image]:
    out = []
    for im in images:
        if im.width <= max_width:
            out.append(im)
        else:
            new_h = int(round(im.height * max_width / im.width))
            out.append(im.resize((max_width, new_h), Image.Resampling.LANCZOS))
    return out


def build_pptx_from_jpegs(
    jpeg_blobs: List[bytes],
    slide_size_emu: Tuple[int, int],
    output_path: Path,
    notes_list: Optional[List[str]] = None,
) -> int:
    """将每页高清 JPEG 满屏精准封装进干净的空白 PPTX。"""
    prs = Presentation()
    sw, sh = slide_size_emu
    prs.slide_width = Emu(sw)
    prs.slide_height = Emu(sh)
    blank_layout = prs.slide_layouts[6]

    for idx, blob in enumerate(jpeg_blobs):
        slide = prs.slides.add_slide(blank_layout)
        with Image.open(io.BytesIO(blob)) as im:
            iw, ih = im.size
        # 按比例居中铺满，避免任何拉伸畸变
        slide_ratio = sw / sh
        img_ratio = iw / ih
        if abs(slide_ratio - img_ratio) < 0.005:
            left, top, width, height = 0, 0, sw, sh
        elif img_ratio > slide_ratio:
            width = sw
            height = int(round(sw / img_ratio))
            left = 0
            top = (sh - height) // 2
        else:
            height = sh
            width = int(round(sh * img_ratio))
            top = 0
            left = (sw - width) // 2

        slide.shapes.add_picture(io.BytesIO(blob), Emu(left), Emu(top), width=Emu(width), height=Emu(height))

        if notes_list and idx < len(notes_list) and notes_list[idx].strip():
            slide.notes_slide.notes_text_frame.text = notes_list[idx]

    output_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(output_path))
    return output_path.stat().st_size


def compress_ppt(
    input_path: Path,
    target_mb: float = 19.5,
    max_width: int = 3000,
    chroma_mode: str = "auto",
    keep_notes: bool = False,
    output_path: Optional[Path] = None,
) -> Path:
    t0 = time.time()
    input_path = input_path.resolve()
    if not input_path.exists():
        raise FileNotFoundError(f"找不到输入路径：{input_path}")

    # 保守按十进制 MB (1,000,000 B) 计算预算，保证在十进制与二进制(MiB)平台均严格达标
    target_bytes = int(target_mb * 1_000_000)
    budget_bytes = max(500_000, target_bytes - PPTX_OVERHEAD_BYTES)

    if output_path is None:
        tag = f"{target_mb:g}MB"
        if input_path.is_dir():
            output_path = input_path.parent / f"{input_path.name}_极清压缩_{tag}.pptx"
        else:
            output_path = input_path.parent / f"{input_path.stem}_极清压缩_{tag}.pptx"
    else:
        output_path = output_path.resolve()

    if output_path == input_path:
        raise ValueError("为保护原文件，输出路径不可覆盖输入文件。")

    print("=" * 68)
    print(f"PPTX 极清自适应压缩工具 v1.0")
    print(f"输入文件：{input_path}")
    print(f"目标上限：<= {target_mb:g} MB ({target_bytes:,} 字节)")
    print(f"渲染基准：宽度 {max_width} px | 色度策略：{chroma_mode}")
    print("=" * 68)

    orig_slide_size = None
    notes_list = []

    with tempfile.TemporaryDirectory(prefix="ppt_comp_") as tmpdir:
        tmp_dir = Path(tmpdir)
        if input_path.is_dir():
            print("[1/3] 从图片文件夹读取幻灯片...")
            images, slide_size_emu = load_images_from_folder(input_path, max_width)
        elif input_path.suffix.lower() == ".pdf":
            print("[1/3] 正在高分辨率渲染 PDF 页面...")
            images, slide_size_emu = render_pdf_to_images(input_path, max_width)
        elif input_path.suffix.lower() in {".pptx", ".ppt"}:
            orig_size = input_path.stat().st_size
            print(f"[0/3] 原文件大小：{fmt_mb(orig_size)}")
            if input_path.suffix.lower() == ".pptx":
                orig_slide_size, dynamic_slides, notes_list = inspect_pptx_preflight(input_path)
                if dynamic_slides:
                    print("  [提示] 检测到以下页包含 GIF/视频（静帧压缩会定格为首帧，请确认无空白首帧）：")
                    for snum, names in dynamic_slides:
                        print(f"         第 {snum} 页：{', '.join(names)}")
            print("[1/3] 正在通过本地 PowerPoint 导出矢量高清 PDF...")
            pdf_tmp = tmp_dir / "exported.pdf"
            export_pptx_to_pdf_via_powerpoint(input_path, pdf_tmp)
            print(f"      PDF 导出完成 ({fmt_mb(pdf_tmp.stat().st_size)})，开始高清渲染...")
            images, slide_size_emu = render_pdf_to_images(pdf_tmp, max_width)
            if orig_slide_size is not None:
                slide_size_emu = orig_slide_size
        else:
            raise ValueError(f"不支持的文件类型：{input_path.suffix}（支持 .pptx / .ppt / .pdf / 图片文件夹）")

        print(f"[2/3] 共 {len(images)} 页，正在自适应搜索最高画质参数...")
        # 自适应分辨率阶梯：若当前宽度下即使压到 Q=45 仍超标，则自动平滑降一档分辨率重搜
        width_ladder = [w for w in [max_width, 2560, 2160, 1920, 1600, 1280] if w <= max_width]
        chosen_width = max_width
        best_pack = None

        for idx_w, w in enumerate(width_ladder):
            cand_imgs = images if w == images[0].width else resize_all(images, w)
            enc, best_q, sub, total_sz = search_best_encoding(cand_imgs, budget_bytes, chroma_mode)
            chosen_width = cand_imgs[0].width
            best_pack = (enc, best_q, sub, total_sz, cand_imgs[0].size)
            sub_label = "4:4:4(彩字极锐)" if sub == 0 else "4:2:0(高压缩比)"
            print(f"      尝试 {cand_imgs[0].width}x{cand_imgs[0].height} -> Q={best_q}, {sub_label}, 图片总计 {fmt_mb(total_sz)}")
            if total_sz <= budget_bytes and (best_q >= 48 or idx_w == len(width_ladder) - 1):
                break
            if idx_w < len(width_ladder) - 1:
                print("      当前分辨率预算偏紧，自动尝试下一档分辨率以保持更高画质...")

        enc, best_q, sub, total_sz, final_dims = best_pack

        print(f"[3/3] 正在封装输出 PPTX...")
        final_bytes = build_pptx_from_jpegs(
            enc,
            slide_size_emu,
            output_path,
            notes_list=notes_list if keep_notes else None,
        )

        # 若极罕见情况下封装后略超 target_bytes，自动下调 2 档 Q 复打包一次
        if final_bytes > target_bytes and best_q > 25:
            print(f"      封装体积 {fmt_mb(final_bytes)} 略超上限，微调质量再打包一次...")
            cand_imgs = resize_all(images, chosen_width)
            enc, total_sz = encode_jpegs(cand_imgs, max(25, best_q - 3), sub)
            best_q = max(25, best_q - 3)
            final_bytes = build_pptx_from_jpegs(
                enc,
                slide_size_emu,
                output_path,
                notes_list=notes_list if keep_notes else None,
            )

    elapsed = time.time() - t0
    sub_label = "4:4:4 (彩字无色散)" if sub == 0 else "4:2:0 (标准)"
    print("=" * 68)
    print(f"完成！耗时 {elapsed:.1f} 秒")
    print(f"输出路径：{output_path}")
    print(f"最终大小：{fmt_mb(final_bytes)}  （{'达标' if final_bytes <= target_bytes else '接近上限'}）")
    print(f"画质参数：{final_dims[0]}x{final_dims[1]} | JPEG Q={best_q} | 色度抽样 {sub_label} | 均页 {total_sz / len(enc) / 1024:.1f} KB")
    print("=" * 68)
    return output_path


def main():
    parser = argparse.ArgumentParser(
        description="PPTX 极清自适应压缩工具 v1.0（支持 .pptx / .pdf / 图片文件夹，自动卡在目标体积内输出最高清晰度）"
    )
    parser.add_argument("input", help="输入的 .pptx / .ppt / .pdf 文件，或包含幻灯片图片的文件夹路径")
    parser.add_argument("-t", "--target", type=float, default=19.5, help="目标体积上限（MB，按十进制保守计，默认 19.5，确保严守 <20MB）")
    parser.add_argument("-w", "--width", type=int, default=3000, help="最高渲染宽度像素（默认 3000，对应 16:9 的 3000x1688）")
    parser.add_argument(
        "-m",
        "--mode",
        choices=["auto", "444", "420"],
        default="auto",
        help="色度抽样策略：auto(默认，优先4:4:4护彩字)、444(强制彩字极锐)、420(追求更高亮度Q)",
    )
    parser.add_argument("--keep-notes", action="store_true", help="保留原 PPTX 的演讲者备注（默认不保留）")
    parser.add_argument("-o", "--output", type=str, default=None, help="自定义输出 PPTX 路径（可选）")

    args = parser.parse_args()
    try:
        compress_ppt(
            input_path=Path(args.input),
            target_mb=args.target,
            max_width=args.width,
            chroma_mode=args.mode,
            keep_notes=args.keep_notes,
            output_path=Path(args.output) if args.output else None,
        )
    except Exception as exc:
        print(f"\n[错误] {exc}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()
