# -*- coding: utf-8 -*-
"""PPT 工具（Windows）

功能：
0) PPT 每页变成图片，并生成“图片化”的新 PPT（仍是 .pptx）
1) PPT 全部统一字体
2) 一键删除全部备注
3) 提取全部备注
4) 本机没有的字体全部替换掉（替换为指定字体）

依赖：
- Windows + 已安装 Microsoft PowerPoint
- pywin32（用于 COM 自动化导出图片）
- python-pptx（用于编辑/生成 pptx）

用法示例：
  python ppt_tools.py --input test.pptx --rasterize
  python ppt_tools.py --input test.pptx --set-font "微软雅黑"
  python ppt_tools.py --input test.pptx --delete-notes
  python ppt_tools.py --input test.pptx --extract-notes notes.txt
  python ppt_tools.py --input test.pptx --replace-missing-fonts "微软雅黑"

可组合：
  python ppt_tools.py --input test.pptx --set-font "微软雅黑" --delete-notes --replace-missing-fonts "微软雅黑"
"""

from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import sys
import tempfile
import time
import unicodedata
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Sequence, Set, Tuple


def _fail(msg: str, code: int = 2) -> None:
    print(f"[ERROR] {msg}", file=sys.stderr)
    raise SystemExit(code)


def _info(msg: str) -> None:
    print(f"[INFO] {msg}")


def _warn(msg: str) -> None:
    print(f"[WARN] {msg}")


def _safe_mkdir(p: Path) -> None:
    p.mkdir(parents=True, exist_ok=True)


def _timestamp() -> str:
    return time.strftime("%Y%m%d-%H%M%S")


def _sanitize_filename(s: str) -> str:
    s = re.sub(r"[\\/:*?\"<>|]", "_", s)
    s = s.strip().strip(".")
    return s or "output"


def _ascii_slug(s: str) -> str:
    """Make a filesystem-friendly ASCII-only slug.

    PowerPoint COM APIs can be fragile with non-ASCII paths.
    """
    s = _sanitize_filename(s)
    s = s.encode("ascii", errors="ignore").decode("ascii")
    s = re.sub(r"[^A-Za-z0-9._-]+", "_", s)
    s = re.sub(r"_+", "_", s).strip("_")
    return s or "ppt"


def _is_ascii(s: str) -> bool:
    try:
        s.encode("ascii")
        return True
    except Exception:
        return False


def _compute_export_size_px(
    slide_w_points: float,
    slide_h_points: float,
    *,
    long_edge_px: Optional[int] = None,
    width_px: Optional[int] = None,
    height_px: Optional[int] = None,
) -> Tuple[Optional[int], Optional[int]]:
    """Compute export size for PowerPoint image export.

    PowerPoint expects pixel dimensions for Export(scaleWidth, scaleHeight).
    If both width_px and height_px are provided, use them.
    If only one is provided, infer the other using slide aspect ratio.
    If long_edge_px is provided, set max(width,height)=long_edge_px.
    If nothing is provided, return (None, None) to use PowerPoint defaults.
    """
    if width_px is not None and height_px is not None:
        return int(width_px), int(height_px)

    if slide_w_points <= 0 or slide_h_points <= 0:
        return None, None

    aspect = float(slide_w_points) / float(slide_h_points)

    if width_px is not None:
        w = int(width_px)
        h = int(round(w / aspect))
        return w, max(h, 1)

    if height_px is not None:
        h = int(height_px)
        w = int(round(h * aspect))
        return max(w, 1), h

    if long_edge_px is not None:
        le = int(long_edge_px)
        if le <= 0:
            return None, None
        if slide_w_points >= slide_h_points:
            w = le
            h = int(round(le / aspect))
            return w, max(h, 1)
        else:
            h = le
            w = int(round(le * aspect))
            return max(w, 1), h

    return None, None


# ---------- Installed fonts detection (Windows) ----------

def get_installed_fonts_windows() -> Set[str]:
    """Return a case-insensitive set of installed font family names on Windows.

    We primarily read the Fonts registry entries. Values typically look like:
      "Arial (TrueType)" -> "arial.ttf"
    We normalize by removing suffixes like "(TrueType)".
    """

    def normalize(name: str) -> str:
        name = name.strip()
        name = re.sub(r"\s*\(.*?\)\s*$", "", name).strip()
        # Normalize full-width / half-width differences a bit
        name = unicodedata.normalize("NFKC", name)
        return name.casefold()

    fonts: Set[str] = set()

    # 1) Prefer a GDI enumeration (tends to include localized names like “微软雅黑”)
    try:
        import ctypes
        from ctypes import wintypes

        LF_FACESIZE = 32

        class LOGFONTW(ctypes.Structure):
            _fields_ = [
                ("lfHeight", wintypes.LONG),
                ("lfWidth", wintypes.LONG),
                ("lfEscapement", wintypes.LONG),
                ("lfOrientation", wintypes.LONG),
                ("lfWeight", wintypes.LONG),
                ("lfItalic", wintypes.BYTE),
                ("lfUnderline", wintypes.BYTE),
                ("lfStrikeOut", wintypes.BYTE),
                ("lfCharSet", wintypes.BYTE),
                ("lfOutPrecision", wintypes.BYTE),
                ("lfClipPrecision", wintypes.BYTE),
                ("lfQuality", wintypes.BYTE),
                ("lfPitchAndFamily", wintypes.BYTE),
                ("lfFaceName", wintypes.WCHAR * LF_FACESIZE),
            ]

        class ENUMLOGFONTEXW(ctypes.Structure):
            _fields_ = [
                ("elfLogFont", LOGFONTW),
                ("elfFullName", wintypes.WCHAR * 64),
                ("elfStyle", wintypes.WCHAR * 32),
                ("elfScript", wintypes.WCHAR * 32),
            ]

        gdi32 = ctypes.WinDLL("gdi32", use_last_error=True)
        user32 = ctypes.WinDLL("user32", use_last_error=True)

        GetDC = user32.GetDC
        GetDC.argtypes = [wintypes.HWND]
        GetDC.restype = wintypes.HDC

        ReleaseDC = user32.ReleaseDC
        ReleaseDC.argtypes = [wintypes.HWND, wintypes.HDC]
        ReleaseDC.restype = wintypes.INT

        # int EnumFontFamiliesExW(HDC, LPLOGFONTW, FONTENUMPROCW, LPARAM, DWORD);
        EnumFontFamiliesExW = gdi32.EnumFontFamiliesExW
        EnumFontFamiliesExW.argtypes = [wintypes.HDC, ctypes.POINTER(LOGFONTW), ctypes.c_void_p, wintypes.LPARAM, wintypes.DWORD]
        EnumFontFamiliesExW.restype = wintypes.INT

        hdc = GetDC(None)
        if hdc:
            seen: Set[str] = set()

            @ctypes.WINFUNCTYPE(ctypes.c_int, ctypes.POINTER(ENUMLOGFONTEXW), ctypes.c_void_p, wintypes.DWORD, wintypes.LPARAM)
            def enum_proc(lpelfe, _lpntme, _FontType, _lParam):
                try:
                    face = lpelfe.contents.elfLogFont.lfFaceName
                    if face:
                        key = normalize(face)
                        if key and key not in seen:
                            seen.add(key)
                except Exception:
                    pass
                return 1

            lf = LOGFONTW()
            lf.lfCharSet = 1  # DEFAULT_CHARSET
            lf.lfFaceName = ""  # enumerate all
            EnumFontFamiliesExW(hdc, ctypes.byref(lf), enum_proc, 0, 0)
            ReleaseDC(None, hdc)

            fonts |= seen
    except Exception:
        # GDI enumeration may fail in restricted environments; fall back to registry.
        pass

    # 2) Registry fallback / supplement
    try:
        import winreg  # type: ignore
    except Exception:
        if not fonts:
            _warn("winreg 不可用；无法检测本机字体，将跳过缺失字体替换的‘缺失检测’")
        return fonts

    keys = [
        (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\\Microsoft\\Windows NT\\CurrentVersion\\Fonts"),
        (winreg.HKEY_CURRENT_USER, r"SOFTWARE\\Microsoft\\Windows NT\\CurrentVersion\\Fonts"),
    ]

    for hive, subkey in keys:
        try:
            with winreg.OpenKey(hive, subkey) as k:
                i = 0
                while True:
                    try:
                        value_name, _value_data, _value_type = winreg.EnumValue(k, i)
                    except OSError:
                        break
                    i += 1
                    if value_name:
                        fonts.add(normalize(value_name))
        except FileNotFoundError:
            continue
        except Exception as e:
            _warn(f"读取字体注册表失败：{e}")

    # Secondary heuristic: if registry is weird, also consider font filenames.
    # (We don't parse TTF name tables to keep it lightweight.)
    fonts_dir = Path(os.environ.get("WINDIR", r"C:\\Windows")) / "Fonts"
    if fonts_dir.exists():
        for fp in fonts_dir.iterdir():
            if fp.suffix.lower() in {".ttf", ".otf", ".ttc"}:
                fonts.add(fp.stem.casefold())

    return fonts


# ---------- PowerPoint COM export ----------

@dataclass(frozen=True)
class PptComExportResult:
    slide_width_points: float
    slide_height_points: float
    exported_images: List[Path]


def export_slides_to_images_via_com(pptx_path: Path, out_dir: Path, image_type: str = "PNG") -> PptComExportResult:
    """Backward-compatible wrapper (no explicit size control).

    Prefer using export_slides_to_images() which also supports resolution controls
    and safer export paths.
    """
    return export_slides_to_images(pptx_path, out_dir, image_type=image_type)


def export_slides_to_images(
    pptx_path: Path,
    out_dir: Path,
    *,
    image_type: str = "PNG",
    long_edge_px: Optional[int] = None,
    width_px: Optional[int] = None,
    height_px: Optional[int] = None,
) -> PptComExportResult:
    """Export slides to images (COM), with optional size controls.

    PowerPoint's Export is fragile with non-ASCII paths. This function always
    exports to an ASCII-only temp dir then copies into out_dir.
    """
    try:
        import win32com.client  # type: ignore
    except Exception:
        _fail("缺少 pywin32 或无法导入 win32com.client。请先安装 requirements.txt，并确保是 Windows。")

    pptx_path = pptx_path.resolve()
    if not pptx_path.exists():
        _fail(f"找不到输入文件：{pptx_path}")

    _safe_mkdir(out_dir)

    # Always export to a COM-safe ASCII dir, then copy to target.
    com_export_dir = Path(tempfile.gettempdir()) / f"ppt_export_{_ascii_slug(pptx_path.stem)}_{_timestamp()}"
    if com_export_dir.exists():
        shutil.rmtree(com_export_dir)
    _safe_mkdir(com_export_dir)

    app = win32com.client.DispatchEx("PowerPoint.Application")
    app.Visible = 1
    presentation = None
    try:
        presentation = app.Presentations.Open(str(pptx_path), ReadOnly=True, Untitled=False, WithWindow=False)
        slide_w = float(presentation.PageSetup.SlideWidth)
        slide_h = float(presentation.PageSetup.SlideHeight)

        w_px, h_px = _compute_export_size_px(
            slide_w,
            slide_h,
            long_edge_px=long_edge_px,
            width_px=width_px,
            height_px=height_px,
        )

        if w_px is not None and h_px is not None:
            presentation.Export(str(com_export_dir), image_type, w_px, h_px)
        else:
            presentation.Export(str(com_export_dir), image_type)

        exported = sorted(com_export_dir.glob(f"*.{image_type.lower()}"))
        if not exported:
            exported = sorted(com_export_dir.glob(f"*.{image_type.upper()}"))
        if not exported:
            _fail(f"导出失败：{com_export_dir} 下未找到导出的图片")

        copied: List[Path] = []
        for img in exported:
            dst = out_dir / img.name
            shutil.copy2(img, dst)
            copied.append(dst)

        return PptComExportResult(
            slide_width_points=slide_w,
            slide_height_points=slide_h,
            exported_images=copied,
        )
    finally:
        try:
            if presentation is not None:
                presentation.Close()
        except Exception:
            pass
        try:
            app.Quit()
        except Exception:
            pass
        try:
            shutil.rmtree(com_export_dir)
        except Exception:
            pass


# ---------- python-pptx operations ----------

def _iter_text_runs(prs) -> Iterable[Tuple[object, object]]:
    """Yield (shape, run) for runs we can access.

    Notes:
    - python-pptx doesn't support GroupShapes traversal; group text may be skipped.
    """
    for slide in prs.slides:
        for shape in slide.shapes:
            # TextFrame
            if getattr(shape, "has_text_frame", False):
                tf = shape.text_frame
                for para in tf.paragraphs:
                    for run in para.runs:
                        yield shape, run

            # Table cells
            if getattr(shape, "has_table", False):
                table = shape.table
                for row in table.rows:
                    for cell in row.cells:
                        for para in cell.text_frame.paragraphs:
                            for run in para.runs:
                                yield shape, run


def _set_run_font_everywhere(run, font_name: str) -> None:
    """Set font for a run including East Asian/Complex Script fallbacks.

    python-pptx's run.font.name typically writes latin fonts; PowerPoint often
    renders CJK using a separate 'ea' font. This ensures both are set.
    """
    run.font.name = font_name
    try:
        from pptx.oxml.ns import qn  # type: ignore

        rPr = run._r.get_or_add_rPr()  # pylint: disable=protected-access
        # a:latin
        latin = rPr.find(qn("a:latin"))
        if latin is None:
            latin = rPr.makeelement(qn("a:latin"))
            rPr.append(latin)
        latin.set("typeface", font_name)

        # a:ea (East Asian)
        ea = rPr.find(qn("a:ea"))
        if ea is None:
            ea = rPr.makeelement(qn("a:ea"))
            rPr.append(ea)
        ea.set("typeface", font_name)

        # a:cs (Complex Script)
        cs = rPr.find(qn("a:cs"))
        if cs is None:
            cs = rPr.makeelement(qn("a:cs"))
            rPr.append(cs)
        cs.set("typeface", font_name)
    except Exception:
        # Best-effort: if XML manipulation fails, latin font is still set.
        pass


def set_all_fonts(pptx_in: Path, pptx_out: Path, font_name: str) -> None:
    from pptx import Presentation  # type: ignore

    prs = Presentation(str(pptx_in))
    changed = 0
    for _shape, run in _iter_text_runs(prs):
        if (run.font.name or "") != font_name:
            _set_run_font_everywhere(run, font_name)
            changed += 1

    prs.save(str(pptx_out))
    _info(f"统一字体完成：改动 {changed} 个文本 run -> {pptx_out.name}")


def replace_missing_fonts(pptx_in: Path, pptx_out: Path, fallback_font: str, installed_fonts: Optional[Set[str]] = None) -> None:
    """Replace run fonts not installed on this machine with fallback_font.

    installed_fonts should contain casefolded names.
    """
    from pptx import Presentation  # type: ignore

    installed = installed_fonts if installed_fonts is not None else get_installed_fonts_windows()

    if not installed:
        _warn("未能获取本机字体列表：将按‘遇到空字体名则跳过’处理，只替换能判定为缺失的字体")

    prs = Presentation(str(pptx_in))

    changed = 0
    missing_seen: Dict[str, int] = {}

    for _shape, run in _iter_text_runs(prs):
        run_font = (run.font.name or "").strip()
        if not run_font:
            continue

        # Fonts like "+mj-ea" are subset/placeholder fonts; treat as missing.
        if run_font.startswith("+"):
            missing_seen[run_font] = missing_seen.get(run_font, 0) + 1
            if run.font.name != fallback_font:
                _set_run_font_everywhere(run, fallback_font)
                changed += 1
            continue

        run_key = run_font.casefold()
        # If we have installed list, check it.
        if installed and run_key in installed:
            continue

        # Some fonts appear with variant names; do a loose contains match if registry only has "arial".
        if installed:
            # quick heuristic
            if any(run_key == f or run_key.startswith(f + " ") for f in installed):
                continue

        missing_seen[run_font] = missing_seen.get(run_font, 0) + 1
        if run.font.name != fallback_font:
            _set_run_font_everywhere(run, fallback_font)
            changed += 1

    prs.save(str(pptx_out))

    if missing_seen:
        top = ", ".join([f"{k}({v})" for k, v in sorted(missing_seen.items(), key=lambda kv: kv[1], reverse=True)[:10]])
        _info(f"缺失字体替换完成：替换 {changed} 个 run；检测到缺失字体(Top10)：{top}")
    else:
        _info(f"缺失字体替换完成：未发现需要替换的字体；输出 {pptx_out.name}")


def delete_all_notes(pptx_in: Path, pptx_out: Path) -> None:
    from pptx import Presentation  # type: ignore

    prs = Presentation(str(pptx_in))
    cleared = 0

    for slide in prs.slides:
        # Avoid creating notes if it doesn't exist
        if not getattr(slide, "has_notes_slide", False):
            continue
        try:
            notes_tf = slide.notes_slide.notes_text_frame
            if notes_tf and (notes_tf.text or "").strip():
                notes_tf.text = ""
                cleared += 1
        except Exception:
            # Some decks have weird notes placeholders; ignore.
            continue

    prs.save(str(pptx_out))
    _info(f"删除备注完成：清空 {cleared} 页的备注 -> {pptx_out.name}")


def extract_all_notes(pptx_in: Path, out_path: Path) -> None:
    from pptx import Presentation  # type: ignore

    prs = Presentation(str(pptx_in))

    notes: List[Dict[str, object]] = []

    for idx, slide in enumerate(prs.slides, start=1):
        text = ""
        if getattr(slide, "has_notes_slide", False):
            try:
                text = slide.notes_slide.notes_text_frame.text or ""
            except Exception:
                text = ""
        notes.append({"slide": idx, "notes": text})

    _safe_mkdir(out_path.parent)

    if out_path.suffix.lower() == ".json":
        out_path.write_text(json.dumps(notes, ensure_ascii=False, indent=2), encoding="utf-8")
    else:
        lines: List[str] = []
        for item in notes:
            sidx = item["slide"]
            n = (item["notes"] or "").rstrip()
            lines.append(f"Slide {sidx}:")
            lines.append(n)
            lines.append("")
        out_path.write_text("\n".join(lines), encoding="utf-8")

    _info(f"提取备注完成：{out_path}")


def rasterize_to_pptx(pptx_in: Path, pptx_out: Path, tmp_dir: Path, image_type: str = "PNG") -> None:
    """Export slides to images via COM, then create a new pptx where each slide is a full-size image."""
    rasterize_to_pptx_with_options(
        pptx_in,
        pptx_out,
        tmp_dir,
        image_type=image_type,
        keep_images=True,
    )


def rasterize_to_pptx_with_options(
    pptx_in: Path,
    pptx_out: Path,
    tmp_dir: Path,
    *,
    image_type: str = "PNG",
    long_edge_px: Optional[int] = None,
    width_px: Optional[int] = None,
    height_px: Optional[int] = None,
    keep_images: bool = False,
) -> None:
    """Export slides to images via COM, then create a new pptx where each slide is a full-size image.

    If keep_images is False, tmp_dir will be removed after pptx creation.
    """

    from pptx import Presentation  # type: ignore
    from pptx.util import Emu  # type: ignore

    if tmp_dir.exists():
        shutil.rmtree(tmp_dir)
    _safe_mkdir(tmp_dir)

    export = export_slides_to_images(
        pptx_in,
        tmp_dir,
        image_type=image_type,
        long_edge_px=long_edge_px,
        width_px=width_px,
        height_px=height_px,
    )

    # Convert points to EMU: 1 point = 12700 EMU
    slide_w = int(round(export.slide_width_points * 12700))
    slide_h = int(round(export.slide_height_points * 12700))

    prs = Presentation()
    prs.slide_width = Emu(slide_w)
    prs.slide_height = Emu(slide_h)

    # Ensure blank layout exists
    blank_layout = prs.slide_layouts[6]  # usually blank

    for img in export.exported_images:
        slide = prs.slides.add_slide(blank_layout)
        slide.shapes.add_picture(str(img), 0, 0, width=prs.slide_width, height=prs.slide_height)

    prs.save(str(pptx_out))
    _info(f"图片化 PPT 完成：{pptx_out.name}（共 {len(export.exported_images)} 页）")

    if not keep_images:
        try:
            shutil.rmtree(tmp_dir)
        except Exception:
            pass


def _parse_notes_file(path: Path) -> Dict[int, str]:
    """Parse notes from txt/json.

    Supported:
    - JSON: [{"slide": 1, "notes": "..."}, ...]
    - TXT blocks: "Slide 1:" then note text until next Slide N:
    - TXT lines: one line per slide (empty lines allowed)
    """
    if not path.exists():
        _fail(f"备注文件不存在：{path}")

    if path.suffix.lower() == ".json":
        data = json.loads(path.read_text(encoding="utf-8"))
        if not isinstance(data, list):
            _fail("JSON 备注文件格式应为列表，例如 [{slide:1, notes:""}, ...]")
        out: Dict[int, str] = {}
        for item in data:
            if not isinstance(item, dict):
                continue
            s = item.get("slide")
            n = item.get("notes", "")
            if isinstance(s, int):
                out[s] = "" if n is None else str(n)
        return out

    text = path.read_text(encoding="utf-8")

    # Block format: Slide N:
    block_re = re.compile(r"^\s*Slide\s+(\d+)\s*:\s*$", re.IGNORECASE)
    lines = text.splitlines()
    indices = [i for i, line in enumerate(lines) if block_re.match(line)]
    if indices:
        out: Dict[int, str] = {}
        for j, start in enumerate(indices):
            m = block_re.match(lines[start])
            if not m:
                continue
            slide_no = int(m.group(1))
            end = indices[j + 1] if j + 1 < len(indices) else len(lines)
            block = "\n".join(lines[start + 1 : end]).rstrip("\n")
            out[slide_no] = block
        return out

    # Fallback: line-per-slide
    out = {i + 1: line for i, line in enumerate(lines)}
    return out


def import_notes(pptx_in: Path, pptx_out: Path, notes_file: Path, *, append: bool = False) -> None:
    from pptx import Presentation  # type: ignore

    notes_map = _parse_notes_file(notes_file)
    prs = Presentation(str(pptx_in))

    updated = 0
    for idx, slide in enumerate(prs.slides, start=1):
        if idx not in notes_map:
            continue
        new_text = notes_map[idx]
        try:
            tf = slide.notes_slide.notes_text_frame
            if append and (tf.text or "").strip():
                tf.text = (tf.text.rstrip() + "\n" + new_text).rstrip()
            else:
                tf.text = new_text
            updated += 1
        except Exception:
            continue

    prs.save(str(pptx_out))
    _info(f"导入备注完成：更新 {updated} 页 -> {pptx_out.name}")


# ---------- CLI ----------

def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="PPT 工具（Windows）")
    parser.add_argument("--input", "-i", required=True, help="输入 pptx 文件路径")
    parser.add_argument("--out-dir", default="out", help="输出目录（默认 out）")

    parser.add_argument("--rasterize", action="store_true", help="每页导出为图片并生成图片化PPT")
    parser.add_argument("--image-type", default="PNG", choices=["PNG", "JPG"], help="导出图片格式")
    parser.add_argument("--rasterize-long-edge", type=int, default=None, help="图片化导出精度：长边像素（如 1920/3840）。不填则用 PowerPoint 默认")
    parser.add_argument("--rasterize-width", type=int, default=None, help="图片化导出精度：指定宽度像素（可与 --rasterize-height 联用）")
    parser.add_argument("--rasterize-height", type=int, default=None, help="图片化导出精度：指定高度像素（可与 --rasterize-width 联用）")
    parser.add_argument("--rasterize-keep-images", action="store_true", help="图片化时保留导出的图片目录（默认会删除临时图片）")

    parser.add_argument("--export-images", action="store_true", help="仅导出每页图片（不生成图片化PPT）")
    parser.add_argument("--export-images-dir", default=None, help="仅导出图片的输出目录（默认 out/<name>_images_<ts>）")
    parser.add_argument("--export-long-edge", type=int, default=None, help="导出图片精度：长边像素")
    parser.add_argument("--export-width", type=int, default=None, help="导出图片精度：指定宽度像素")
    parser.add_argument("--export-height", type=int, default=None, help="导出图片精度：指定高度像素")

    parser.add_argument("--set-font", metavar="FONT", help="统一字体为指定字体名")
    parser.add_argument("--replace-missing-fonts", metavar="FALLBACK_FONT", help="把本机缺失字体替换为指定字体")

    parser.add_argument("--delete-notes", action="store_true", help="删除全部备注")
    parser.add_argument("--extract-notes", metavar="PATH", help="提取全部备注到 txt/json")
    parser.add_argument("--import-notes", metavar="PATH", help="从 txt/json 导入备注写入到 PPT")
    parser.add_argument("--append-notes", action="store_true", help="导入备注时追加到原备注末尾")

    args = parser.parse_args(argv)

    pptx_in = Path(args.input)
    if not pptx_in.exists():
        _fail(f"输入文件不存在：{pptx_in}")

    out_dir = Path(args.out_dir)
    _safe_mkdir(out_dir)

    # We chain operations in a predictable order on a working copy.
    work = pptx_in

    # 0) rasterize produces an independent PPT; it doesn't make sense to continue editing it
    # (since it contains only images). So if rasterize is requested, run it last and from current work.

    # 1) set font
    if args.set_font:
        out_path = out_dir / f"{pptx_in.stem}.setfont.{_sanitize_filename(args.set_font)}.{_timestamp()}.pptx"
        set_all_fonts(work, out_path, args.set_font)
        work = out_path

    # 4) replace missing fonts
    if args.replace_missing_fonts:
        out_path = out_dir / f"{pptx_in.stem}.replace-missing.{_sanitize_filename(args.replace_missing_fonts)}.{_timestamp()}.pptx"
        replace_missing_fonts(work, out_path, args.replace_missing_fonts)
        work = out_path

    # 2) delete notes
    if args.delete_notes:
        out_path = out_dir / f"{pptx_in.stem}.nonotes.{_timestamp()}.pptx"
        delete_all_notes(work, out_path)
        work = out_path

    # 3) extract notes
    if args.extract_notes:
        extract_path = Path(args.extract_notes)
        if not extract_path.is_absolute():
            extract_path = out_dir / extract_path
        extract_all_notes(work, extract_path)

    # import notes
    if args.import_notes:
        notes_path = Path(args.import_notes)
        if not notes_path.is_absolute():
            notes_path = Path.cwd() / notes_path
        out_path = out_dir / f"{pptx_in.stem}.import-notes.{_timestamp()}.pptx"
        import_notes(work, out_path, notes_path, append=args.append_notes)
        work = out_path

    # export images only
    if args.export_images:
        if args.export_images_dir:
            img_dir = Path(args.export_images_dir)
            if not img_dir.is_absolute():
                img_dir = out_dir / img_dir
        else:
            img_dir = out_dir / f"{pptx_in.stem}_images_{_timestamp()}"
        export_slides_to_images(
            work,
            img_dir,
            image_type=args.image_type,
            long_edge_px=args.export_long_edge,
            width_px=args.export_width,
            height_px=args.export_height,
        )
        _info(f"导出图片完成：{img_dir}")

    # 0) rasterize last
    if args.rasterize:
        tmp_dir = out_dir / f"_export_{pptx_in.stem}_{_timestamp()}"
        out_path = out_dir / f"{pptx_in.stem}.rasterized.{_timestamp()}.pptx"
        rasterize_to_pptx_with_options(
            work,
            out_path,
            tmp_dir,
            image_type=args.image_type,
            long_edge_px=args.rasterize_long_edge,
            width_px=args.rasterize_width,
            height_px=args.rasterize_height,
            keep_images=bool(args.rasterize_keep_images),
        )

    if not any([
        args.rasterize,
        args.export_images,
        bool(args.set_font),
        bool(args.replace_missing_fonts),
        args.delete_notes,
        bool(args.extract_notes),
        bool(args.import_notes),
    ]):
        _warn("未指定任何操作参数；请用 --help 查看可用功能")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
