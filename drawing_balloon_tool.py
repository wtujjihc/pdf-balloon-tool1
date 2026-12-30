# -*- coding: utf-8 -*-
"""
PDF 图纸尺寸识别、人工框选泡泡标注与金山 WPS 检测单同步导出工具

功能特点：
1. 多引擎识别：自动（PyMuPDF 原生文字优先 → RapidOCR → Umi-OCR）、仅原生文字、内置 RapidOCR、Umi-OCR HTTP API
2. 人工框选模式：拖拽框选尺寸即按顺序自动递进编号（1, 2, 3...），框选模式下也可直接拖动已有泡泡
3. 气泡样式自定义：
   - 样式：空心圆（默认）/ 实心圆 / 空心方框 / 实心方框 / 空心六边形 / 实心六边形
   - 颜色：气泡颜色 & 内部数字颜色均可取色自定义（预览与导出 PDF 完全同步）
   - 大小：气泡半径 & 数字字号实时调节
4. 应用主题自定义：浅色 (默认) / 深色 (夜间) / 工业蓝 / 护眼绿，一键实时切换
5. 清单行内编辑：单击「测量工具」直接下拉选择，双击「原尺寸 / 公差」直接行内修改，附快捷操作按钮
6. 同步导出矢量泡泡 PDF 与金山 WPS 检测单（.xlsx），支持导出后自动调用金山 WPS 表格打开

基础依赖：
    pip install pymupdf requests pillow openpyxl
可选内置离线 OCR：
    pip install rapidocr-onnxruntime
"""

from __future__ import annotations

import base64
import ctypes
import datetime
import json
import faulthandler
import math
import multiprocessing
import os
import re
import shutil
import subprocess
import sys
import threading
import traceback
import tkinter as tk
from dataclasses import dataclass, field
from pathlib import Path
from tkinter import colorchooser, filedialog, messagebox, ttk
from typing import Dict, List, Optional, Tuple

import fitz  # PyMuPDF
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from PIL import Image, ImageEnhance, ImageFilter, ImageTk
import requests


# ---------------------------------------------------------------------------
# 全局常量与主题配置
# ---------------------------------------------------------------------------

SELECTED_RING_HEX = "#E53935"

ENGINE_CHOICES = [
    "自动 (原生优先)",
    "仅 PDF 原生文字",
    "内置 RapidOCR",
    "Umi-OCR 接口",
    "视觉 AI (豆包/Ollama)",
]

VISION_PRESETS = {
    "豆包 (火山方舟)": ("https://ark.cn-beijing.volces.com/api/v3/chat/completions", "doubao-seed-1.6"),
    "本地 Ollama": ("http://localhost:11434/v1/chat/completions", "qwen2.5vl:7b"),
    "自定义 OpenAI 兼容": ("", ""),
}

BUBBLE_STYLES = [
    "空心圆",
    "实心圆",
    "空心方框",
    "实心方框",
    "空心六边形",
    "实心六边形",
]

COMMON_TOOLS = [
    "游标卡尺",
    "数显卡尺",
    "外径千分尺",
    "内径千分尺",
    "高度尺",
    "塞规/针规",
    "螺纹塞规/环规",
    "角度尺",
    "二次元/投影仪",
    "三坐标(CMM)",
    "粗糙度仪",
    "钢直尺",
    "目视",
]

THEMES: Dict[str, Dict[str, str]] = {
    "浅色 (默认)": {
        "bg": "#F3F5F8",
        "panel": "#FFFFFF",
        "fg": "#1F2937",
        "muted": "#5B6472",
        "accent": "#1F6FEB",
        "accent_fg": "#FFFFFF",
        "canvas_bg": "#2B2F36",
        "tree_odd": "#F6F8FB",
        "tree_even": "#FFFFFF",
        "tree_manual": "#FFFDF0",
        "tree_sel": "#DBEAFE",
        "tree_sel_fg": "#111827",
        "heading_bg": "#E6ECF5",
        "border": "#CBD5E1",
        "entry_bg": "#FFFFFF",
    },
    "深色 (夜间)": {
        "bg": "#1E2228",
        "panel": "#262B33",
        "fg": "#E5E7EB",
        "muted": "#9CA3AF",
        "accent": "#3B82F6",
        "accent_fg": "#FFFFFF",
        "canvas_bg": "#14171C",
        "tree_odd": "#232830",
        "tree_even": "#292F38",
        "tree_manual": "#333022",
        "tree_sel": "#1E40AF",
        "tree_sel_fg": "#FFFFFF",
        "heading_bg": "#313844",
        "border": "#3F4856",
        "entry_bg": "#1F242B",
    },
    "工业蓝": {
        "bg": "#EAF0F7",
        "panel": "#F7FAFE",
        "fg": "#162B40",
        "muted": "#4A6078",
        "accent": "#1F4E79",
        "accent_fg": "#FFFFFF",
        "canvas_bg": "#243447",
        "tree_odd": "#EDF3FA",
        "tree_even": "#FFFFFF",
        "tree_manual": "#FFF8E1",
        "tree_sel": "#C7DCF3",
        "tree_sel_fg": "#0F253A",
        "heading_bg": "#D5E2F1",
        "border": "#AFC4DA",
        "entry_bg": "#FFFFFF",
    },
    "护眼绿": {
        "bg": "#ECF3ED",
        "panel": "#F6FAF7",
        "fg": "#1E3328",
        "muted": "#4B6859",
        "accent": "#2E6B4E",
        "accent_fg": "#FFFFFF",
        "canvas_bg": "#243129",
        "tree_odd": "#EEF5EF",
        "tree_even": "#F9FCF9",
        "tree_manual": "#F7F8E4",
        "tree_sel": "#C8E2D2",
        "tree_sel_fg": "#15261D",
        "heading_bg": "#D5E6D9",
        "border": "#A9C4B1",
        "entry_bg": "#FFFFFF",
    },
}


def hex_to_rgb01(hex_color: str) -> Tuple[float, float, float]:
    h = hex_color.strip().lstrip("#")
    if len(h) == 3:
        h = "".join(ch * 2 for ch in h)
    if len(h) != 6:
        return (0.95, 0.72, 0.02)
    try:
        return (int(h[0:2], 16) / 255.0, int(h[2:4], 16) / 255.0, int(h[4:6], 16) / 255.0)
    except ValueError:
        return (0.95, 0.72, 0.02)


def hexagon_points(cx: float, cy: float, r: float) -> List[Tuple[float, float]]:
    return [
        (cx + r * math.cos(math.radians(60 * i)), cy + r * math.sin(math.radians(60 * i)))
        for i in range(6)
    ]


def enable_hidpi() -> None:
    # 开启 MuPDF 最高抗锯齿级别（8 级），保证细线与小字如金山 WPS 般锐利平滑
    try:
        fitz.TOOLS.set_aa_level(8)
    except Exception:
        pass
    if sys.platform.startswith("win"):
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            try:
                ctypes.windll.user32.SetProcessDPIAware()
            except Exception:
                pass


# ---------------------------------------------------------------------------
# 可选内置 RapidOCR（懒加载）
# ---------------------------------------------------------------------------

_RAPID_OCR_INSTANCE = None
_RAPID_OCR_CHECKED = False


def get_rapid_ocr():
    global _RAPID_OCR_INSTANCE, _RAPID_OCR_CHECKED
    if not _RAPID_OCR_CHECKED:
        _RAPID_OCR_CHECKED = True
        try:
            from rapidocr_onnxruntime import RapidOCR  # type: ignore
            _RAPID_OCR_INSTANCE = RapidOCR()
        except Exception:
            _RAPID_OCR_INSTANCE = None
    return _RAPID_OCR_INSTANCE


def has_rapid_ocr() -> bool:
    try:
        import importlib.util
        return importlib.util.find_spec("rapidocr_onnxruntime") is not None
    except Exception:
        return False


def call_rapid_ocr(png_bytes: bytes) -> List[dict]:
    engine = get_rapid_ocr()
    if engine is None:
        raise RuntimeError("未安装内置 RapidOCR，请执行：pip install rapidocr-onnxruntime")
    result, _elapsed = engine(png_bytes)
    if not result:
        return []
    blocks: List[dict] = []
    for item in result:
        if len(item) < 3:
            continue
        box, text, score = item[0], str(item[1]).strip(), float(item[2])
        if text:
            blocks.append({"box": box, "text": text, "score": score})
    return blocks


def call_umi_ocr(api_url: str, png_bytes: bytes, timeout: int = 30) -> List[dict]:
    b64 = base64.b64encode(png_bytes).decode("ascii")
    payload = {"base64": b64, "options": {"data.format": "dict"}}
    resp = requests.post(api_url.rstrip("/"), json=payload, timeout=timeout)
    resp.raise_for_status()
    result = resp.json()
    code = result.get("code")
    if code == 100:
        return result.get("data", [])
    if code == 101:
        return []
    raise RuntimeError(f"Umi-OCR 返回错误 (code={code}): {result.get('data')}")


def call_vision_ai_clip(
    api_url: str,
    api_key: str,
    model_id: str,
    png_bytes: bytes,
    timeout: int = 30,
) -> Dict[str, str]:
    """
    调用兼容 OpenAI 格式的视觉大模型接口（豆包/火山方舟、本地 Ollama、通义千问 VL 等）
    识别单个框选尺寸区域，返回 dict: {raw_text, nominal, upper_tol, lower_tol, tool}
    """
    url = api_url.strip()
    if not url:
        raise RuntimeError("请先在「AI 接口配置」中填写接口地址。")
    if not url.endswith("/chat/completions"):
        url = url.rstrip("/") + "/chat/completions"

    if not model_id.strip():
        raise RuntimeError("请先在「AI 接口配置」中填写模型 ID 或推理接入点 ID。")

    b64 = base64.b64encode(png_bytes).decode("ascii")
    headers = {"Content-Type": "application/json"}
    if api_key.strip():
        headers["Authorization"] = f"Bearer {api_key.strip()}"

    prompt = (
        "你是工程图纸尺寸识别助手。请精确识别图片中的尺寸标注，只返回一个 JSON 对象，不要 markdown 代码块，格式如下："
        '{"raw_text":"原尺寸标注(如Ø25±0.05)","nominal":"公称值数字","upper_tol":"上公差(如+0.05或空)","lower_tol":"下公差(如-0.05或空)","tool":"推荐测量工具(如游标卡尺/外径千分尺/塞规/针规/螺纹塞规/环规/角度尺/二次元/投影仪)"}'
    )
    payload = {
        "model": model_id.strip(),
        "temperature": 0,
        "messages": [
            {
                "role": "user",
                "content": [
                    {"type": "text", "text": prompt},
                    {"type": "image_url", "image_url": {"url": f"data:image/png;base64,{b64}"}},
                ],
            }
        ],
    }

    resp = requests.post(url, headers=headers, json=payload, timeout=timeout)
    resp.raise_for_status()
    data = resp.json()
    content = ""
    choices = data.get("choices", [])
    if choices:
        content = str(choices[0].get("message", {}).get("content", "")).strip()

    # 尝试解析 JSON
    cleaned = re.sub(r"^```(?:json)?\s*|\s*```$", "", content.strip(), flags=re.IGNORECASE)
    m_obj = re.search(r"\{[\s\S]*\}", cleaned)
    if m_obj:
        try:
            obj = json.loads(m_obj.group(0))
            return {
                "raw_text": str(obj.get("raw_text", "")).strip(),
                "nominal": str(obj.get("nominal", "")).strip(),
                "upper_tol": str(obj.get("upper_tol", "")).strip(),
                "lower_tol": str(obj.get("lower_tol", "")).strip(),
                "tool": str(obj.get("tool", "")).strip(),
            }
        except Exception:
            pass

    return {"raw_text": cleaned, "nominal": "", "upper_tol": "", "lower_tol": "", "tool": ""}


def extract_native_page_blocks(page: fitz.Page) -> List[dict]:
    blocks: List[dict] = []
    data = page.get_text("dict")
    for blk in data.get("blocks", []):
        if blk.get("type") != 0:
            continue
        for line in blk.get("lines", []):
            spans = line.get("spans", [])
            if not spans:
                continue
            text = "".join(s.get("text", "") for s in spans).strip()
            if not text:
                continue
            x0 = min(s["bbox"][0] for s in spans)
            y0 = min(s["bbox"][1] for s in spans)
            x1 = max(s["bbox"][2] for s in spans)
            y1 = max(s["bbox"][3] for s in spans)
            blocks.append({"text": text, "score": 1.0, "bbox_pt": (x0, y0, x1, y1)})
    return blocks


def extract_native_clip_text(page: fitz.Page, clip: fitz.Rect) -> str:
    raw = page.get_text("text", clip=clip) or ""
    lines = [ln.strip() for ln in raw.splitlines() if ln.strip()]
    return " ".join(lines).strip()


# ---------------------------------------------------------------------------
# 金山 WPS 表格检测与启动
# ---------------------------------------------------------------------------

def find_wps_spreadsheet_exe() -> Optional[str]:
    for name in ("et.exe", "et", "wps.exe", "wps"):
        found = shutil.which(name)
        if found:
            return found

    if not sys.platform.startswith("win"):
        return None

    local_app = os.environ.get("LOCALAPPDATA", "")
    search_roots = [
        os.path.join(local_app, "Kingsoft", "WPS Office"),
        r"C:\Program Files\Kingsoft\WPS Office",
        r"C:\Program Files (x86)\Kingsoft\WPS Office",
        r"D:\Program Files\Kingsoft\WPS Office",
        r"D:\Kingsoft\WPS Office",
    ]
    for root in search_roots:
        if not root or not os.path.isdir(root):
            continue
        candidates: List[str] = []
        for dirpath, _dirnames, filenames in os.walk(root):
            lower_files = {f.lower(): f for f in filenames}
            if "et.exe" in lower_files:
                candidates.append(os.path.join(dirpath, lower_files["et.exe"]))
            if "wps.exe" in lower_files and not candidates:
                candidates.append(os.path.join(dirpath, lower_files["wps.exe"]))
        if candidates:
            candidates.sort(reverse=True)
            return candidates[0]

    try:
        import winreg
        for reg_root in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
            for subkey in (
                r"SOFTWARE\Kingsoft\Office\6.0\et\Application",
                r"SOFTWARE\WOW6432Node\Kingsoft\Office\6.0\et\Application",
            ):
                try:
                    with winreg.OpenKey(reg_root, subkey) as key:
                        val, _ = winreg.QueryValueEx(key, "Path")
                        exe = os.path.join(val, "et.exe")
                        if os.path.isfile(exe):
                            return exe
                except OSError:
                    continue
    except Exception:
        pass

    return None


def open_with_wps(xlsx_path: str) -> Tuple[bool, str]:
    if not xlsx_path or not os.path.isfile(xlsx_path):
        return False, "检测单文件不存在。"

    wps_exe = find_wps_spreadsheet_exe()
    if wps_exe:
        try:
            subprocess.Popen([wps_exe, xlsx_path], close_fds=True)
            return True, f"已使用金山 WPS 打开：{Path(wps_exe).name}"
        except Exception as exc:
            return False, f"启动金山 WPS 失败：{exc}"

    try:
        if sys.platform.startswith("win"):
            os.startfile(xlsx_path)  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", xlsx_path])
        else:
            subprocess.Popen(["xdg-open", xlsx_path])
        return True, "未检测到金山 WPS 安装路径，已用系统默认表格程序打开。"
    except Exception as exc:
        return False, f"无法打开检测单：{exc}"


# ---------------------------------------------------------------------------
# 数据结构与解析
# ---------------------------------------------------------------------------

@dataclass
class DimensionItem:
    page_index: int
    raw_text: str
    bbox: Tuple[float, float, float, float]
    bubble_pos: Tuple[float, float]
    number: int = 0
    score: float = 1.0
    nominal: str = ""
    upper_tol: str = ""
    lower_tol: str = ""
    tool: str = "游标卡尺"
    source: str = "原生文字"
    note: str = ""
    selected: bool = True
    item_id: int = field(default=0)


DIMENSION_PATTERNS = [
    re.compile(r"[ØøΦφ∅]\s*\d"),
    re.compile(r"\bR\s*\d+(\.\d+)?", re.IGNORECASE),
    re.compile(r"\bM\s*\d+([xX×]\d+(\.\d+)?)?"),
    re.compile(r"\d+(\.\d+)?\s*[±]\s*\d+(\.\d+)?"),
    re.compile(r"\d+(\.\d+)?\s*°"),
    re.compile(r"\b\d+\s*[xX×]\s*\d+(\.\d+)?"),
    re.compile(r"\bC\s*\d+(\.\d+)?", re.IGNORECASE),
    re.compile(r"^\s*[+-]?\d+(\.\d+)?\s*$"),
    re.compile(r"\d+(\.\d+)?\s*[+-]\d+(\.\d+)?"),
]

IGNORE_WORDS = re.compile(
    r"^(比例|图号|材料|重量|审核|批准|设计|日期|共\s*\d+\s*页|第\s*\d+\s*页|A[0-4]|REV|VER|SHEET|SCALE|DATE|PAGE)$",
    re.IGNORECASE,
)


def looks_like_dimension(text: str) -> bool:
    t = text.strip()
    if not t or len(t) > 36:
        return False
    if IGNORE_WORDS.match(t):
        return False
    if re.fullmatch(r"\d{5,}", t):
        return False
    if re.fullmatch(r"20\d{2}[-/.]\d{1,2}[-/.]\d{1,2}", t):
        return False
    return any(pat.search(t) for pat in DIMENSION_PATTERNS)


def parse_dimension_fields(text: str) -> Tuple[str, str, str]:
    t = text.strip().replace("＋", "+").replace("－", "-").replace("—", "-")
    m_sym = re.search(r"(\d+(?:\.\d+)?)\s*±\s*(\d+(?:\.\d+)?)", t)
    if m_sym:
        nom, tol = m_sym.group(1), m_sym.group(2)
        return nom, f"+{tol}", f"-{tol}"
    m_asym = re.search(r"(\d+(?:\.\d+)?)\s*([+-]\d+(?:\.\d+)?)\s*[/\s]\s*([+-]\d+(?:\.\d+)?)", t)
    if m_asym:
        return m_asym.group(1), m_asym.group(2), m_asym.group(3)
    m_num = re.search(r"(\d+(?:\.\d+)?)", t)
    if m_num:
        return m_num.group(1), "", ""
    return "", "", ""


def format_tolerance_text(upper_tol: str, lower_tol: str) -> str:
    up = upper_tol.strip()
    lo = lower_tol.strip()
    if not up and not lo:
        return "-"
    if up and lo:
        if up.startswith("+") and lo.startswith("-") and up[1:] == lo[1:]:
            return f"±{up[1:]}"
        return f"{up} / {lo}"
    return up or lo


def suggest_tool(raw_text: str, upper_tol: str = "", lower_tol: str = "") -> str:
    t = raw_text.strip()
    if re.search(r"M\s*\d+", t, re.IGNORECASE):
        return "螺纹塞规/环规"
    if "°" in t:
        return "角度尺"
    if re.search(r"^\s*R\s*\d+", t, re.IGNORECASE):
        return "二次元/投影仪"
    if re.search(r"Ra\s*\d+", t, re.IGNORECASE):
        return "粗糙度仪"

    tol_vals: List[float] = []
    for s in (upper_tol, lower_tol):
        try:
            tol_vals.append(abs(float(s.replace("+", "").replace("-", ""))))
        except ValueError:
            pass
    if tol_vals and min(tol_vals) <= 0.02:
        if any(ch in t for ch in ("Ø", "ø", "Φ", "φ", "∅")):
            return "塞规/针规"
        return "外径千分尺"
    return "游标卡尺"


def compute_default_bubble_pos(
    bbox: Tuple[float, float, float, float],
    page_w: float,
    page_h: float,
    offset: float = 26.0,
) -> Tuple[float, float]:
    x0, y0, x1, y1 = bbox
    bx = x1 + offset if x1 + offset + 14 < page_w else max(18.0, x0 - offset)
    by = y0 - offset * 0.65 if y0 - offset * 0.65 - 14 > 0 else min(page_h - 18.0, y1 + offset * 0.65)
    return (bx, by)


def compute_outer_triangle_and_leader(
    bubble_pos: Tuple[float, float],
    bbox: Tuple[float, float, float, float],
    radius: float,
    tri_len: float = 9.0,
    tri_half_w: float = 4.2,
) -> Optional[Tuple[Tuple[float, float], Tuple[float, float], List[Tuple[float, float]], List[Tuple[float, float]]]]:
    bx, by = bubble_pos
    x0, y0, x1, y1 = bbox
    cx, cy = (x0 + x1) / 2.0, (y0 + y1) / 2.0
    dx, dy = cx - bx, cy - by
    dist = math.hypot(dx, dy)
    if dist < 1e-3:
        return None

    ux, uy = dx / dist, dy / dist

    tx, ty = cx, cy
    t_candidates: List[float] = []
    if abs(dx) > 1e-6:
        for edge_x in (x0, x1):
            t = (edge_x - bx) / dx
            if 0 < t <= 1.0:
                iy = by + t * dy
                if y0 - 1e-3 <= iy <= y1 + 1e-3:
                    t_candidates.append(t)
    if abs(dy) > 1e-6:
        for edge_y in (y0, y1):
            t = (edge_y - by) / dy
            if 0 < t <= 1.0:
                ix = bx + t * dx
                if x0 - 1e-3 <= ix <= x1 + 1e-3:
                    t_candidates.append(t)

    if t_candidates:
        t_hit = min(t_candidates)
        tx = bx + t_hit * dx
        ty = by + t_hit * dy

    hit_dist = math.hypot(tx - bx, ty - by)
    if hit_dist <= radius + 1.0:
        return None

    collar_len = min(tri_len, max(3.5, hit_dist - radius))
    collar_hw = collar_len * (tri_half_w / tri_len)
    base_cx = bx + ux * (radius - 0.6)
    base_cy = by + uy * (radius - 0.6)
    collar_tip = (bx + ux * (radius + collar_len), by + uy * (radius + collar_len))
    collar_l = (base_cx - uy * collar_hw, base_cy + ux * collar_hw)
    collar_r = (base_cx + uy * collar_hw, base_cy - ux * collar_hw)
    outer_collar_tri = [collar_tip, collar_l, collar_r]

    sx, sy = collar_tip
    if hit_dist - radius <= collar_len + 4.0:
        return (sx, sy), (tx, ty), [], outer_collar_tri

    actual_len = min(tri_len, max(3.5, hit_dist - (radius + collar_len)))
    actual_hw = actual_len * (tri_half_w / tri_len)
    p_base_x = tx - ux * actual_len
    p_base_y = ty - uy * actual_len
    p_l = (p_base_x - uy * actual_hw, p_base_y + ux * actual_hw)
    p_r = (p_base_x + uy * actual_hw, p_base_y - ux * actual_hw)

    return (sx, sy), (p_base_x, p_base_y), [(tx, ty), p_l, p_r], outer_collar_tri


# ---------------------------------------------------------------------------
# 导出：自定义样式泡泡 PDF & 金山 WPS 检测单 (.xlsx)
# ---------------------------------------------------------------------------

def export_ballooned_pdf(
    src_pdf_path: str,
    dst_pdf_path: str,
    items: List[DimensionItem],
    bubble_style: str = "空心圆",
    bubble_color_hex: str = "#F2B705",
    text_color_hex: str = "#F2B705",
    bubble_radius: float = 11.0,
    font_size: float = 9.0,
) -> None:
    doc = fitz.open(src_pdf_path)
    b_rgb = hex_to_rgb01(bubble_color_hex)
    t_rgb = hex_to_rgb01(text_color_hex)
    is_solid = bubble_style.startswith("实心")

    by_page: Dict[int, List[DimensionItem]] = {}
    for it in items:
        if it.selected:
            by_page.setdefault(it.page_index, []).append(it)

    for page_idx, page_items in by_page.items():
        if page_idx < 0 or page_idx >= len(doc):
            continue
        page = doc[page_idx]
        for it in page_items:
            x0, y0, x1, y1 = it.bbox
            bx, by = it.bubble_pos

            page.draw_rect(fitz.Rect(x0, y0, x1, y1), color=b_rgb, width=0.6)

            geom = compute_outer_triangle_and_leader((bx, by), it.bbox, bubble_radius)
            if geom is not None:
                start_pt, end_pt, data_tri, collar_tri = geom
                if collar_tri:
                    page.draw_polyline(
                        [fitz.Point(*p) for p in collar_tri],
                        color=b_rgb,
                        fill=b_rgb,
                        closePath=True,
                        width=0.4,
                    )
                if data_tri:
                    page.draw_line(fitz.Point(*start_pt), fitz.Point(*end_pt), color=b_rgb, width=1.1)
                    page.draw_polyline(
                        [fitz.Point(*p) for p in data_tri],
                        color=b_rgb,
                        fill=b_rgb,
                        closePath=True,
                        width=0.4,
                    )

            fill_color = b_rgb if is_solid else None
            stroke_color = b_rgb

            if "圆" in bubble_style:
                page.draw_circle(
                    fitz.Point(bx, by),
                    bubble_radius,
                    color=stroke_color,
                    fill=fill_color,
                    width=1.6,
                )
            elif "方框" in bubble_style:
                page.draw_rect(
                    fitz.Rect(bx - bubble_radius, by - bubble_radius, bx + bubble_radius, by + bubble_radius),
                    color=stroke_color,
                    fill=fill_color,
                    width=1.6,
                )
            else:  # 六边形
                pts = hexagon_points(bx, by, bubble_radius)
                page.draw_polyline(
                    [fitz.Point(*p) for p in pts],
                    color=stroke_color,
                    fill=fill_color,
                    closePath=True,
                    width=1.6,
                )

            label = str(it.number)
            eff_fs = font_size if len(label) <= 2 else max(6.5, font_size - 1.5)
            text_rect = fitz.Rect(
                bx - bubble_radius,
                by - bubble_radius * 0.72,
                bx + bubble_radius,
                by + bubble_radius * 0.9,
            )
            page.insert_textbox(
                text_rect,
                label,
                fontsize=eff_fs,
                fontname="helv",
                color=t_rgb,
                align=fitz.TEXT_ALIGN_CENTER,
            )

    doc.save(dst_pdf_path, garbage=4, deflate=True)
    doc.close()


def export_wps_inspection_sheet(
    dst_xlsx_path: str,
    src_pdf_path: str,
    items: List[DimensionItem],
    blank_cols: int = 8,
) -> None:
    """按最新 A4 竖版「检验单」模板导出 WPS 表格（大字居中表头、两行信息区、右侧 1~8 等宽、底部编程签字/班长签字）"""
    from openpyxl.worksheet.datavalidation import DataValidation

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "检验单"
    ws.views.sheetView[0].showGridLines = True

    total_cols = 4 + blank_cols
    last_col_letter = get_column_letter(total_cols)

    title_fill = PatternFill("solid", fgColor="1F4E79")
    meta_label_fill = PatternFill("solid", fgColor="EDF2F8")
    header_fill = PatternFill("solid", fgColor="2F5597")
    num_hdr_fill = PatternFill("solid", fgColor="DCE6F1")
    bubble_fill = PatternFill("solid", fgColor="FFF8D6")
    input_fill = PatternFill("solid", fgColor="FFFFFF")

    thin = Side(style="thin", color="8C9AA8")
    med_dark = Side(style="medium", color="1F4E79")
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)

    font_name = "Microsoft YaHei"
    title_font = Font(name=font_name, size=24, bold=True, color="FFFFFF")
    meta_label_font = Font(name=font_name, size=10, bold=True, color="1F4E79")
    meta_val_font = Font(name=font_name, size=10, color="1A1A1A")
    header_font = Font(name=font_name, size=10, bold=True, color="FFFFFF")
    num_hdr_font = Font(name=font_name, size=10, bold=True, color="1F4E79")
    body_font = Font(name=font_name, size=9.5, color="1A1A1A")
    bubble_font = Font(name=font_name, size=10, bold=True, color="C79200")
    sign_font = Font(name=font_name, size=10.5, bold=True, color="1F4E79")

    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left = Alignment(horizontal="left", vertical="center", wrap_text=True)

    # 第 1 行：大字居中表头「检验单」
    ws.merge_cells(f"A1:{last_col_letter}1")
    ws["A1"] = "检验单"
    ws["A1"].font = title_font
    ws["A1"].fill = title_fill
    ws["A1"].alignment = center
    ws.row_dimensions[1].height = 48

    drawing_name = Path(src_pdf_path).name
    today_str = datetime.date.today().strftime("%Y-%m-%d")

    # 第 2 行：图纸名称（左宽） | 日期（右）
    ws.row_dimensions[2].height = 26
    ws.cell(2, 1, "图纸名称").font = meta_label_font
    ws.cell(2, 1).fill = meta_label_fill
    ws.cell(2, 1).alignment = center
    ws.merge_cells("B2:G2")
    ws.cell(2, 2, drawing_name).font = meta_val_font
    ws.cell(2, 2).fill = input_fill
    ws.cell(2, 2).alignment = left

    ws.merge_cells("H2:I2")
    ws.cell(2, 8, "日期").font = meta_label_font
    ws.cell(2, 8).fill = meta_label_fill
    ws.cell(2, 8).alignment = center
    ws.merge_cells(f"J2:{last_col_letter}2")
    ws.cell(2, 10, today_str).font = meta_val_font
    ws.cell(2, 10).fill = input_fill
    ws.cell(2, 10).alignment = center
    ws.cell(2, 10).number_format = "YYYY-MM-DD"
    for c in range(1, total_cols + 1):
        ws.cell(2, c).border = border_all

    # 第 3 行：检验员（左宽） | 白班/夜班（右下拉）
    ws.row_dimensions[3].height = 26
    ws.cell(3, 1, "检验员").font = meta_label_font
    ws.cell(3, 1).fill = meta_label_fill
    ws.cell(3, 1).alignment = center
    ws.merge_cells("B3:G3")
    ws.cell(3, 2, "").font = meta_val_font
    ws.cell(3, 2).fill = input_fill
    ws.cell(3, 2).alignment = left

    ws.merge_cells("H3:I3")
    ws.cell(3, 8, "白班/夜班").font = meta_label_font
    ws.cell(3, 8).fill = meta_label_fill
    ws.cell(3, 8).alignment = center
    ws.merge_cells(f"J3:{last_col_letter}3")
    ws.cell(3, 10, "").font = meta_val_font
    ws.cell(3, 10).fill = input_fill
    ws.cell(3, 10).alignment = center
    for c in range(1, total_cols + 1):
        ws.cell(3, c).border = border_all

    dv_shift = DataValidation(type="list", formula1='"白班,夜班"', allow_blank=True)
    dv_shift.promptTitle = "班次"
    dv_shift.prompt = "请选择白班或夜班"
    ws.add_data_validation(dv_shift)
    dv_shift.add("J3")

    # 第 4 行：气泡号 | 数值 | 公差 | 检测工具 | 1..8
    ws.row_dimensions[4].height = 28
    for c_idx, h_text in enumerate(["气泡号", "数值", "公差", "检测工具"], start=1):
        cell = ws.cell(4, c_idx, h_text)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center
        cell.border = Border(left=thin, right=thin, top=med_dark, bottom=med_dark)
    for num in range(1, blank_cols + 1):
        c_idx = 4 + num
        cell = ws.cell(4, c_idx, num)
        cell.font = num_hdr_font
        cell.fill = num_hdr_fill
        cell.alignment = center
        cell.number_format = "0"
        cell.border = Border(left=thin, right=thin, top=med_dark, bottom=med_dark)

    selected_items = [it for it in items if it.selected]
    start_row = 5
    total_data_rows = max(len(selected_items), 26)

    for i in range(total_data_rows):
        r = start_row + i
        ws.row_dimensions[r].height = 25
        it = selected_items[i] if i < len(selected_items) else None

        c_num = ws.cell(r, 1, it.number if it else None)
        c_num.fill = bubble_fill
        c_num.font = bubble_font
        c_num.alignment = center

        val_text = ""
        tol_text = ""
        tool_text = ""
        if it is not None:
            val_text = it.nominal if it.nominal else it.raw_text
            tol_text = format_tolerance_text(it.upper_tol, it.lower_tol)
            if tol_text == "-":
                tol_text = ""
            tool_text = it.tool

        for c_idx, val in ((2, val_text), (3, tol_text), (4, tool_text)):
            cell = ws.cell(r, c_idx, val if it else None)
            cell.font = body_font
            cell.fill = input_fill
            cell.alignment = center

        for c_idx in range(5, total_cols + 1):
            cell = ws.cell(r, c_idx, None)
            cell.fill = input_fill
            cell.font = body_font
            cell.alignment = center

        for c in range(1, total_cols + 1):
            ws.cell(r, c).border = border_all

    tool_list = '"' + ",".join(COMMON_TOOLS) + '"'
    dv_tool = DataValidation(type="list", formula1=tool_list, allow_blank=True)
    dv_tool.promptTitle = "检测工具"
    dv_tool.prompt = "可下拉选择或手动输入"
    ws.add_data_validation(dv_tool)
    dv_tool.add(f"D{start_row}:D{start_row + total_data_rows - 1}")

    # 备注行
    note_row = start_row + total_data_rows
    ws.row_dimensions[note_row].height = 26
    ws.cell(note_row, 1, "备注").font = meta_label_font
    ws.cell(note_row, 1).fill = meta_label_fill
    ws.cell(note_row, 1).alignment = center
    ws.merge_cells(start_row=note_row, start_column=2, end_row=note_row, end_column=total_cols)
    ws.cell(note_row, 2, "").font = body_font
    ws.cell(note_row, 2).fill = input_fill
    ws.cell(note_row, 2).alignment = left
    for c in range(1, total_cols + 1):
        ws.cell(note_row, c).border = border_all

    # 底部左右签字栏（编程签字 / 班长签字）
    sign_row = note_row + 1
    ws.row_dimensions[sign_row].height = 36

    ws.merge_cells(start_row=sign_row, start_column=1, end_row=sign_row, end_column=2)
    ws.cell(sign_row, 1, "编程签字").font = sign_font
    ws.cell(sign_row, 1).fill = meta_label_fill
    ws.cell(sign_row, 1).alignment = center

    ws.merge_cells(start_row=sign_row, start_column=3, end_row=sign_row, end_column=6)
    ws.cell(sign_row, 3, "").font = meta_val_font
    ws.cell(sign_row, 3).fill = input_fill
    ws.cell(sign_row, 3).alignment = center

    ws.merge_cells(start_row=sign_row, start_column=7, end_row=sign_row, end_column=8)
    ws.cell(sign_row, 7, "班长签字").font = sign_font
    ws.cell(sign_row, 7).fill = meta_label_fill
    ws.cell(sign_row, 7).alignment = center

    ws.merge_cells(start_row=sign_row, start_column=9, end_row=sign_row, end_column=total_cols)
    ws.cell(sign_row, 9, "").font = meta_val_font
    ws.cell(sign_row, 9).fill = input_fill
    ws.cell(sign_row, 9).alignment = center

    for c in range(1, total_cols + 1):
        ws.cell(sign_row, c).border = border_all

    # 列宽：右侧 1~8 列（E:L）完全相等
    ws.column_dimensions["A"].width = 8.5   # 气泡号
    ws.column_dimensions["B"].width = 10.5  # 数值
    ws.column_dimensions["C"].width = 9.5   # 公差
    ws.column_dimensions["D"].width = 13.0  # 检测工具
    for c_idx in range(5, total_cols + 1):
        ws.column_dimensions[get_column_letter(c_idx)].width = 8.5

    ws.page_margins.left = 0.3
    ws.page_margins.right = 0.3
    ws.page_margins.top = 0.35
    ws.page_margins.bottom = 0.35
    ws.page_margins.header = 0.2
    ws.page_margins.footer = 0.2

    ws.freeze_panes = "A5"
    ws.page_setup.orientation = ws.ORIENTATION_PORTRAIT
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1 if total_data_rows <= 26 else 0
    ws.print_title_rows = "1:4"

    wb.save(dst_xlsx_path)

# ---------------------------------------------------------------------------
# Tkinter 主应用
# ---------------------------------------------------------------------------

class DrawingBalloonApp(tk.Tk):
    QUALITY_LEVELS = {"WPS原寸锐利 (推荐)": 1.0, "2x超采样抗锯齿": 2.0, "扫描件锐化增强": 1.0}
    MAX_RENDER_PIXELS = 28_000_000
    TREE_COLS = ("num", "page", "raw", "tol", "tool", "source")

    def __init__(self) -> None:
        super().__init__()
        self.title("PDF 图纸高清气泡标注与金山 WPS 检测单工具")
        self.geometry("1500x900")
        self._apply_window_icon()
        self.minsize(1200, 740)

        self.pdf_path: Optional[str] = None
        self.doc: Optional[fitz.Document] = None
        self.last_xlsx_path: Optional[str] = None
        self.current_page: int = 0
        self.zoom: float = 1.6
        self.ocr_dpi: int = 240
        self.crop_ocr_dpi: int = 320

        self.items: List[DimensionItem] = []
        self._next_id: int = 1
        self._next_number: int = 1
        self.selected_item_id: Optional[int] = None

        # 可自定义的状态变量
        self.mode_var = tk.StringVar(value="box")
        self.engine_var = tk.StringVar(value=ENGINE_CHOICES[0])
        self.theme_var = tk.StringVar(value="浅色 (默认)")
        self.page_input_var = tk.StringVar(value="0")
        self.show_cur_page_only_var = tk.BooleanVar(value=False)
        self.ai_preset_var = tk.StringVar(value="豆包 (火山方舟)")
        self.ai_url_var = tk.StringVar(value=VISION_PRESETS["豆包 (火山方舟)"][0])
        self.ai_key_var = tk.StringVar(value="")
        self.ai_model_var = tk.StringVar(value=VISION_PRESETS["豆包 (火山方舟)"][1])

        self.bubble_style_var = tk.StringVar(value="空心圆")
        self.bubble_color_var = tk.StringVar(value="#F2B705")
        self.text_color_var = tk.StringVar(value="#F2B705")
        self.radius_var = tk.DoubleVar(value=11.0)
        self.fontsize_var = tk.DoubleVar(value=9.0)

        self._dragging_item: Optional[DimensionItem] = None
        self._drag_offset: Tuple[float, float] = (0.0, 0.0)
        self._box_start: Optional[Tuple[float, float]] = None
        self._box_rect_id: Optional[int] = None
        self._inline_editor: Optional[tk.Widget] = None

        self._tk_img: Optional[ImageTk.PhotoImage] = None
        self._img_scale: float = 1.0
        self._bg_img_id: Optional[int] = None
        self._tile_after_id: Optional[str] = None
        self._last_tile_key: Optional[Tuple] = None

        self._style = ttk.Style(self)
        try:
            self._style.theme_use("clam")
        except Exception:
            pass

        self._build_ui()
        self.apply_theme(self.theme_var.get())
        self._bind_shortcuts()

    def _bind_shortcuts(self) -> None:
        self.bind("<Escape>", self._on_escape)
        self.bind("<Delete>", self._on_delete_key)

    def _on_escape(self, _event: tk.Event) -> None:
        if self._inline_editor is not None:
            self._close_inline_editor()
        else:
            self.set_mode("select")

    def _on_delete_key(self, _event: tk.Event) -> None:
        if isinstance(self.focus_get(), (tk.Entry, ttk.Entry, ttk.Combobox)):
            return
        self.delete_selected()

    # ------------------------------------------------------------------
    # 动态主题切换
    # ------------------------------------------------------------------

    def apply_theme(self, theme_name: str) -> None:
        t = THEMES.get(theme_name, THEMES["浅色 (默认)"])
        self.configure(bg=t["bg"])

        s = self._style
        s.configure(".", background=t["bg"], foreground=t["fg"], font=("Microsoft YaHei", 9))
        s.configure("TFrame", background=t["bg"])
        s.configure("TLabel", background=t["bg"], foreground=t["fg"])
        s.configure("Muted.TLabel", background=t["bg"], foreground=t["muted"])
        s.configure("TLabelframe", background=t["bg"], bordercolor=t["border"])
        s.configure("TLabelframe.Label", background=t["bg"], foreground=t["fg"], font=("Microsoft YaHei", 9, "bold"))
        s.configure("TCheckbutton", background=t["bg"], foreground=t["fg"])
        s.configure("TRadiobutton", background=t["bg"], foreground=t["fg"])
        s.map("TCheckbutton", background=[("active", t["bg"])])
        s.map("TRadiobutton", background=[("active", t["bg"])])

        s.configure("TButton", background=t["panel"], foreground=t["fg"], bordercolor=t["border"], padding=(8, 4))
        s.map("TButton", background=[("active", t["heading_bg"])])

        s.configure(
            "Accent.TButton",
            background=t["accent"],
            foreground=t["accent_fg"],
            bordercolor=t["accent"],
            font=("Microsoft YaHei", 9, "bold"),
            padding=(10, 4),
        )
        s.map("Accent.TButton", background=[("active", t["accent"])])

        s.configure("TEntry", fieldbackground=t["entry_bg"], foreground=t["fg"], bordercolor=t["border"])
        s.configure("TCombobox", fieldbackground=t["entry_bg"], foreground=t["fg"], bordercolor=t["border"])
        s.configure("TSpinbox", fieldbackground=t["entry_bg"], foreground=t["fg"], bordercolor=t["border"])

        s.configure(
            "Treeview",
            background=t["panel"],
            fieldbackground=t["panel"],
            foreground=t["fg"],
            rowheight=28,
            bordercolor=t["border"],
            font=("Microsoft YaHei", 9),
        )
        s.configure(
            "Treeview.Heading",
            background=t["heading_bg"],
            foreground=t["fg"],
            bordercolor=t["border"],
            font=("Microsoft YaHei", 9, "bold"),
        )
        s.map(
            "Treeview",
            background=[("selected", t["tree_sel"])],
            foreground=[("selected", t["tree_sel_fg"])],
        )

        self.tree.tag_configure("odd", background=t["tree_odd"], foreground=t["fg"])
        self.tree.tag_configure("even", background=t["tree_even"], foreground=t["fg"])
        self.tree.tag_configure("manual", background=t["tree_manual"], foreground=t["fg"])

        self.canvas.configure(bg=t["canvas_bg"])
        self.lbl_num_badge.configure(bg=t["panel"], fg=self.text_color_var.get())
        self.count_label.configure(foreground=t["accent"])
        self.status_bar.configure(background=t["panel"], foreground=t["fg"])

    # ------------------------------------------------------------------
    # 界面构建
    # ------------------------------------------------------------------

    def _apply_window_icon(self) -> None:
        """为程序主窗口加载应用图标（兼容源码运行与 PyInstaller 打包）"""
        base_dir = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
        ico_file = base_dir / "app_icon.ico"
        png_file = base_dir / "app_icon.png"
        try:
            if os.name == "nt" and ico_file.exists():
                self.iconbitmap(default=str(ico_file))
        except Exception:
            pass
        try:
            if png_file.exists():
                self._app_icon_photo = tk.PhotoImage(file=str(png_file))
                self.iconphoto(True, self._app_icon_photo)
        except Exception:
            pass

    def _build_ui(self) -> None:
        top_container = ttk.Frame(self, padding=(8, 6))
        top_container.pack(side=tk.TOP, fill=tk.X)

        # 第一行：文件、模式、主题、导出
        row1 = ttk.Frame(top_container)
        row1.pack(fill=tk.X, pady=(0, 4))

        ttk.Button(row1, text="打开 PDF 图纸", command=self.open_pdf).pack(side=tk.LEFT, padx=2)
        ttk.Separator(row1, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=6)

        ttk.Label(row1, text="模式:").pack(side=tk.LEFT)
        ttk.Radiobutton(
            row1, text="手动框选尺寸 (自动递进)", variable=self.mode_var, value="box", command=self._on_mode_change
        ).pack(side=tk.LEFT, padx=3)
        ttk.Radiobutton(
            row1, text="选择 / 拖动泡泡", variable=self.mode_var, value="select", command=self._on_mode_change
        ).pack(side=tk.LEFT, padx=3)

        self.box_recog_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(row1, text="框选时自动识别", variable=self.box_recog_var).pack(side=tk.LEFT, padx=4)

        ttk.Separator(row1, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=6)
        ttk.Label(row1, text="主题:").pack(side=tk.LEFT)
        theme_cb = ttk.Combobox(
            row1,
            textvariable=self.theme_var,
            values=list(THEMES.keys()),
            state="readonly",
            width=11,
        )
        theme_cb.pack(side=tk.LEFT, padx=(3, 6))
        theme_cb.bind("<<ComboboxSelected>>", lambda _e: self.apply_theme(self.theme_var.get()))

        ttk.Button(row1, text="用 WPS 打开检测单", command=self.open_last_in_wps).pack(side=tk.RIGHT, padx=2)
        ttk.Button(
            row1,
            text="导出气泡 PDF + 金山 WPS 检测单",
            style="Accent.TButton",
            command=self.export_all,
        ).pack(side=tk.RIGHT, padx=3)
        self.auto_open_wps_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(row1, text="导出后自动开WPS", variable=self.auto_open_wps_var).pack(side=tk.RIGHT, padx=4)

        # 第二行：识别引擎与 Umi-OCR
        row2 = ttk.Frame(top_container)
        row2.pack(fill=tk.X)

        ttk.Label(row2, text="识别引擎:").pack(side=tk.LEFT)
        ttk.Combobox(
            row2, textvariable=self.engine_var, values=ENGINE_CHOICES, state="readonly", width=16
        ).pack(side=tk.LEFT, padx=(3, 8))

        ttk.Label(row2, text="Umi-OCR 地址:").pack(side=tk.LEFT)
        self.api_var = tk.StringVar(value="http://127.0.0.1:1224/api/ocr")
        ttk.Entry(row2, textvariable=self.api_var, width=26).pack(side=tk.LEFT, padx=3)

        self.filter_dim_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(row2, text="筛选尺寸", variable=self.filter_dim_var).pack(side=tk.LEFT, padx=4)

        self.btn_recog_page = ttk.Button(row2, text="自动识别本页", command=lambda: self.run_recognize(all_pages=False))
        self.btn_recog_page.pack(side=tk.LEFT, padx=2)
        self.btn_recog_all = ttk.Button(row2, text="全部页", command=lambda: self.run_recognize(all_pages=True))
        self.btn_recog_all.pack(side=tk.LEFT, padx=2)
        ttk.Button(row2, text="AI 接口配置", command=self.open_ai_config_dialog).pack(side=tk.LEFT, padx=(6, 2))

        rapid_status = "内置 RapidOCR: 已安装" if has_rapid_ocr() else "内置 RapidOCR: 未安装 (可选 pip install rapidocr-onnxruntime)"
        ttk.Label(row2, text=rapid_status, style="Muted.TLabel").pack(side=tk.RIGHT, padx=4)

        # 主分栏
        paned = ttk.PanedWindow(self, orient=tk.HORIZONTAL)
        paned.pack(fill=tk.BOTH, expand=True, padx=6, pady=(0, 6))

        # 左侧：高清 PDF 画布 + 气泡样式工具栏
        left_frame = ttk.Frame(paned)
        paned.add(left_frame, weight=3)

        nav_bar = ttk.Frame(left_frame, padding=(4, 3))
        nav_bar.pack(side=tk.TOP, fill=tk.X)

        ttk.Button(nav_bar, text="|◀", width=3, command=lambda: self.goto_page(0)).pack(side=tk.LEFT, padx=1)
        ttk.Button(nav_bar, text="◀", width=3, command=self.prev_page).pack(side=tk.LEFT, padx=1)
        page_entry = ttk.Entry(nav_bar, textvariable=self.page_input_var, width=4, justify="center")
        page_entry.pack(side=tk.LEFT, padx=(2, 1))
        page_entry.bind("<Return>", lambda _e: self.jump_to_input_page())
        self.page_label_var = tk.StringVar(value="/ 0 页")
        ttk.Label(nav_bar, textvariable=self.page_label_var, width=6, anchor="w").pack(side=tk.LEFT, padx=(1, 2))
        ttk.Button(nav_bar, text="▶", width=3, command=self.next_page).pack(side=tk.LEFT, padx=1)
        ttk.Button(nav_bar, text="▶|", width=3, command=self.last_page).pack(side=tk.LEFT, padx=1)

        ttk.Separator(nav_bar, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=5)
        ttk.Button(nav_bar, text="－", width=3, command=lambda: self.change_zoom(0.84)).pack(side=tk.LEFT, padx=1)
        self.zoom_var = tk.StringVar(value="160%")
        ttk.Label(nav_bar, textvariable=self.zoom_var, width=5, anchor="center").pack(side=tk.LEFT)
        ttk.Button(nav_bar, text="＋", width=3, command=lambda: self.change_zoom(1.20)).pack(side=tk.LEFT, padx=1)
        ttk.Button(nav_bar, text="适应宽度", command=self.fit_width).pack(side=tk.LEFT, padx=2)

        ttk.Separator(nav_bar, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=5)
        ttk.Label(nav_bar, text="清晰度:").pack(side=tk.LEFT)
        self.quality_var = tk.StringVar(value="WPS原寸锐利 (推荐)")
        quality_cb = ttk.Combobox(
            nav_bar, textvariable=self.quality_var, values=list(self.QUALITY_LEVELS.keys()), state="readonly", width=10
        )
        quality_cb.pack(side=tk.LEFT, padx=2)
        quality_cb.bind("<<ComboboxSelected>>", lambda _e: self.render_page())

        # 气泡样式、颜色、大小与数字颜色大小控制栏
        style_bar = ttk.Frame(left_frame, padding=(4, 2))
        style_bar.pack(side=tk.TOP, fill=tk.X)

        ttk.Label(style_bar, text="气泡样式:").pack(side=tk.LEFT)
        style_cb = ttk.Combobox(
            style_bar, textvariable=self.bubble_style_var, values=BUBBLE_STYLES, state="readonly", width=9
        )
        style_cb.pack(side=tk.LEFT, padx=(2, 6))
        style_cb.bind("<<ComboboxSelected>>", lambda _e: self.redraw_overlays())

        ttk.Label(style_bar, text="气泡色:").pack(side=tk.LEFT)
        self.btn_bubble_color = tk.Button(
            style_bar, width=3, bg=self.bubble_color_var.get(), relief="solid", bd=1,
            command=self.pick_bubble_color, cursor="hand2"
        )
        self.btn_bubble_color.pack(side=tk.LEFT, padx=(2, 6))

        ttk.Label(style_bar, text="大小:").pack(side=tk.LEFT)
        r_spin = ttk.Spinbox(
            style_bar, from_=6, to=30, increment=1, textvariable=self.radius_var, width=4,
            command=self.redraw_overlays
        )
        r_spin.pack(side=tk.LEFT, padx=(2, 8))
        r_spin.bind("<Return>", lambda _e: self.redraw_overlays())

        ttk.Separator(style_bar, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=4)

        ttk.Label(style_bar, text="数字色:").pack(side=tk.LEFT)
        self.btn_text_color = tk.Button(
            style_bar, width=3, bg=self.text_color_var.get(), relief="solid", bd=1,
            command=self.pick_text_color, cursor="hand2"
        )
        self.btn_text_color.pack(side=tk.LEFT, padx=(2, 6))

        ttk.Label(style_bar, text="字号:").pack(side=tk.LEFT)
        fs_spin = ttk.Spinbox(
            style_bar, from_=6, to=24, increment=0.5, textvariable=self.fontsize_var, width=4,
            command=self.redraw_overlays
        )
        fs_spin.pack(side=tk.LEFT, padx=(2, 6))
        fs_spin.bind("<Return>", lambda _e: self.redraw_overlays())

        # 快捷配色按钮
        ttk.Button(
            style_bar, text="重置黄空心", command=self.reset_default_bubble_style
        ).pack(side=tk.RIGHT, padx=2)

        canvas_container = ttk.Frame(left_frame)
        canvas_container.pack(fill=tk.BOTH, expand=True)

        self.canvas = tk.Canvas(canvas_container, bg="#2B2F36", cursor="crosshair", highlightthickness=0)
        def _xview(*args):
            self.canvas.xview(*args)
            self._schedule_tile_render()

        def _yview(*args):
            self.canvas.yview(*args)
            self._schedule_tile_render()

        h_scroll = ttk.Scrollbar(canvas_container, orient=tk.HORIZONTAL, command=_xview)
        v_scroll = ttk.Scrollbar(canvas_container, orient=tk.VERTICAL, command=_yview)
        self.canvas.configure(xscrollcommand=h_scroll.set, yscrollcommand=v_scroll.set)
        self.canvas.bind("<Configure>", lambda _e: self._schedule_tile_render(80))

        self.canvas.grid(row=0, column=0, sticky="nsew")
        v_scroll.grid(row=0, column=1, sticky="ns")
        h_scroll.grid(row=1, column=0, sticky="ew")
        canvas_container.rowconfigure(0, weight=1)
        canvas_container.columnconfigure(0, weight=1)

        self.canvas.bind("<ButtonPress-1>", self.on_canvas_press)
        self.canvas.bind("<B1-Motion>", self.on_canvas_drag)
        self.canvas.bind("<ButtonRelease-1>", self.on_canvas_release)
        self.canvas.bind("<ButtonPress-2>", self._pan_start)
        self.canvas.bind("<B2-Motion>", self._pan_move)
        self.canvas.bind("<ButtonPress-3>", self._pan_start)
        self.canvas.bind("<B3-Motion>", self._pan_move)
        self.canvas.bind("<Control-MouseWheel>", self.on_ctrl_wheel)

        # 右侧：泡泡清单与编辑面板
        right_frame = ttk.Frame(paned, padding=(6, 2))
        paned.add(right_frame, weight=2)

        list_header = ttk.Frame(right_frame)
        list_header.pack(fill=tk.X, pady=(0, 3))
        ttk.Label(list_header, text="泡泡图清单（双击可改 / 测量工具可直接下拉）", font=("Microsoft YaHei", 9, "bold")).pack(
            side=tk.LEFT
        )
        self.count_label_var = tk.StringVar(value="共 0 项 | 下一个 #1")
        self.count_label = ttk.Label(list_header, textvariable=self.count_label_var)
        self.count_label.pack(side=tk.RIGHT)

        quick_bar = ttk.Frame(right_frame, padding=(0, 2, 0, 5))
        quick_bar.pack(fill=tk.X)
        ttk.Button(quick_bar, text="框选添加", command=lambda: self.set_mode("box")).pack(side=tk.LEFT, padx=2)
        ttk.Button(quick_bar, text="+ 新增行", command=self.add_manual_row).pack(side=tk.LEFT, padx=2)
        ttk.Button(quick_bar, text="删除选中", command=self.delete_selected).pack(side=tk.LEFT, padx=2)
        ttk.Button(quick_bar, text="按顺序重排", command=self.renumber_sequential).pack(side=tk.LEFT, padx=2)
        ttk.Button(quick_bar, text="按位置重排", command=self.renumber_by_position).pack(side=tk.LEFT, padx=2)
        ttk.Button(quick_bar, text="清空", command=self.clear_all_items).pack(side=tk.RIGHT, padx=2)
        ttk.Checkbutton(
            quick_bar,
            text="仅当前页",
            variable=self.show_cur_page_only_var,
            command=self.refresh_tree,
        ).pack(side=tk.RIGHT, padx=4)

        tree_frame = ttk.Frame(right_frame)
        tree_frame.pack(fill=tk.BOTH, expand=True)

        self.tree = ttk.Treeview(tree_frame, columns=self.TREE_COLS, show="headings", selectmode="browse")
        self.tree.heading("num", text="泡泡")
        self.tree.heading("page", text="页")
        self.tree.heading("raw", text="原尺寸 ✎")
        self.tree.heading("tol", text="公差 ✎")
        self.tree.heading("tool", text="测量工具 ▾")
        self.tree.heading("source", text="来源")

        self.tree.column("num", width=52, anchor="center")
        self.tree.column("page", width=34, anchor="center")
        self.tree.column("raw", width=116, anchor="w")
        self.tree.column("tol", width=94, anchor="center")
        self.tree.column("tool", width=114, anchor="center")
        self.tree.column("source", width=74, anchor="center")

        tree_vsb = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=self.tree.yview)
        tree_hsb = ttk.Scrollbar(tree_frame, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=tree_vsb.set, xscrollcommand=tree_hsb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        tree_vsb.grid(row=0, column=1, sticky="ns")
        tree_hsb.grid(row=1, column=0, sticky="ew")
        tree_frame.rowconfigure(0, weight=1)
        tree_frame.columnconfigure(0, weight=1)

        self.tree.bind("<<TreeviewSelect>>", self.on_tree_select)
        self.tree.bind("<Double-1>", self.on_tree_double_click)
        self.tree.bind("<ButtonRelease-1>", self.on_tree_single_click)

        # 下方详情编辑表单
        edit_box = ttk.LabelFrame(right_frame, text="当前泡泡详细参数", padding=8)
        edit_box.pack(fill=tk.X, pady=(6, 2))

        self.ed_num_label = tk.StringVar(value="-")
        self.ed_raw = tk.StringVar()
        self.ed_nom = tk.StringVar()
        self.ed_up = tk.StringVar()
        self.ed_lo = tk.StringVar()
        self.ed_tool = tk.StringVar(value="游标卡尺")
        self.ed_note = tk.StringVar()

        ttk.Label(edit_box, text="泡泡编号:").grid(row=0, column=0, sticky="e", padx=(4, 2), pady=3)
        self.lbl_num_badge = tk.Label(
            edit_box,
            textvariable=self.ed_num_label,
            font=("Microsoft YaHei", 10, "bold"),
            fg=self.text_color_var.get(),
            bg="#FFFFFF",
            width=6,
            relief="solid",
            bd=1,
        )
        self.lbl_num_badge.grid(row=0, column=1, sticky="w", padx=(0, 6), pady=3)

        ttk.Label(edit_box, text="原尺寸:").grid(row=0, column=2, sticky="e", padx=(4, 2), pady=3)
        self.entry_raw = ttk.Entry(edit_box, textvariable=self.ed_raw, width=18)
        self.entry_raw.grid(row=0, column=3, sticky="ew", padx=(0, 4), pady=3)
        self.entry_raw.bind("<Return>", lambda _e: self.apply_edit())

        ttk.Label(edit_box, text="公称值:").grid(row=1, column=0, sticky="e", padx=(4, 2), pady=3)
        e_nom = ttk.Entry(edit_box, textvariable=self.ed_nom, width=14)
        e_nom.grid(row=1, column=1, sticky="ew", padx=(0, 6), pady=3)
        e_nom.bind("<Return>", lambda _e: self.apply_edit())

        ttk.Label(edit_box, text="测量工具:").grid(row=1, column=2, sticky="e", padx=(4, 2), pady=3)
        self.combo_tool = ttk.Combobox(edit_box, textvariable=self.ed_tool, values=COMMON_TOOLS, width=16)
        self.combo_tool.grid(row=1, column=3, sticky="ew", padx=(0, 4), pady=3)
        self.combo_tool.bind("<Return>", lambda _e: self.apply_edit())

        ttk.Label(edit_box, text="上公差:").grid(row=2, column=0, sticky="e", padx=(4, 2), pady=3)
        e_up = ttk.Entry(edit_box, textvariable=self.ed_up, width=14)
        e_up.grid(row=2, column=1, sticky="ew", padx=(0, 6), pady=3)
        e_up.bind("<Return>", lambda _e: self.apply_edit())

        ttk.Label(edit_box, text="下公差:").grid(row=2, column=2, sticky="e", padx=(4, 2), pady=3)
        e_lo = ttk.Entry(edit_box, textvariable=self.ed_lo, width=14)
        e_lo.grid(row=2, column=3, sticky="ew", padx=(0, 4), pady=3)
        e_lo.bind("<Return>", lambda _e: self.apply_edit())

        ttk.Label(edit_box, text="备注:").grid(row=3, column=0, sticky="e", padx=(4, 2), pady=3)
        e_note = ttk.Entry(edit_box, textvariable=self.ed_note)
        e_note.grid(row=3, column=1, columnspan=3, sticky="ew", padx=(0, 4), pady=3)
        e_note.bind("<Return>", lambda _e: self.apply_edit())

        edit_box.columnconfigure(1, weight=1)
        edit_box.columnconfigure(3, weight=1)

        btn_edit_row = ttk.Frame(edit_box)
        btn_edit_row.grid(row=4, column=0, columnspan=4, sticky="ew", pady=(6, 0))
        ttk.Button(btn_edit_row, text="从原尺寸解析公称/公差", command=self.parse_from_raw_entry).pack(side=tk.LEFT)
        ttk.Button(btn_edit_row, text="保存修改", style="Accent.TButton", command=self.apply_edit).pack(side=tk.RIGHT)

        wps_path = find_wps_spreadsheet_exe()
        wps_hint = f"已检测到 WPS：{Path(wps_path).name}" if wps_path else "未检测到 WPS（导出时用默认表格打开）"
        self.status_var = tk.StringVar(
            value=f"就绪：可随时调整气泡样式/颜色/大小、数字颜色/字号及应用主题（{wps_hint}）。"
        )
        self.status_bar = ttk.Label(self, textvariable=self.status_var, relief=tk.SUNKEN, anchor="w", padding=(6, 3))
        self.status_bar.pack(side=tk.BOTTOM, fill=tk.X)

    # ------------------------------------------------------------------
    # 气泡样式与颜色选择
    # ------------------------------------------------------------------

    def pick_bubble_color(self) -> None:
        _rgb, hex_val = colorchooser.askcolor(color=self.bubble_color_var.get(), title="选择气泡颜色")
        if hex_val:
            self.bubble_color_var.set(hex_val)
            self.btn_bubble_color.configure(bg=hex_val)
            self.redraw_overlays()

    def pick_text_color(self) -> None:
        _rgb, hex_val = colorchooser.askcolor(color=self.text_color_var.get(), title="选择数字颜色")
        if hex_val:
            self.text_color_var.set(hex_val)
            self.btn_text_color.configure(bg=hex_val)
            self.lbl_num_badge.configure(fg=hex_val)
            self.redraw_overlays()

    def reset_default_bubble_style(self) -> None:
        self.bubble_style_var.set("空心圆")
        self.bubble_color_var.set("#F2B705")
        self.text_color_var.set("#F2B705")
        self.radius_var.set(11.0)
        self.fontsize_var.set(9.0)
        self.btn_bubble_color.configure(bg="#F2B705")
        self.btn_text_color.configure(bg="#F2B705")
        self.lbl_num_badge.configure(fg="#F2B705")
        self.redraw_overlays()

    # ------------------------------------------------------------------
    # 行内编辑与测量工具下拉
    # ------------------------------------------------------------------

    def _close_inline_editor(self) -> None:
        if self._inline_editor is not None:
            try:
                self._inline_editor.destroy()
            except Exception:
                pass
            self._inline_editor = None

    def on_tree_single_click(self, event: tk.Event) -> None:
        col = self.tree.identify_column(event.x)
        row_id = self.tree.identify_row(event.y)
        if col == "#5" and row_id:
            self._spawn_inline_editor(row_id, col)

    def on_tree_double_click(self, event: tk.Event) -> None:
        col = self.tree.identify_column(event.x)
        row_id = self.tree.identify_row(event.y)
        if row_id and col in ("#3", "#4", "#5"):
            self._spawn_inline_editor(row_id, col)

    def _spawn_inline_editor(self, row_id: str, col_id: str) -> None:
        self._close_inline_editor()
        bbox = self.tree.bbox(row_id, col_id)
        if not bbox:
            return
        x, y, w, h = bbox
        item = self._find_item(int(row_id))
        if item is None:
            return

        if col_id == "#5":
            var = tk.StringVar(value=item.tool)
            cb = ttk.Combobox(self.tree, textvariable=var, values=COMMON_TOOLS)
            cb.place(x=x, y=y, width=w, height=h)
            cb.focus_set()

            def commit_tool(_e=None) -> None:
                item.tool = var.get().strip() or "游标卡尺"
                self._close_inline_editor()
                self.refresh_tree()
                if self.selected_item_id == item.item_id:
                    self.ed_tool.set(item.tool)
                self.status_var.set(f"泡泡 #{item.number} 测量工具已改为：{item.tool}")

            cb.bind("<<ComboboxSelected>>", commit_tool)
            cb.bind("<Return>", commit_tool)
            cb.bind("<FocusOut>", lambda _e: self._close_inline_editor())
            self._inline_editor = cb
            self.after(30, lambda: cb.event_generate("<Down>") if cb.winfo_exists() else None)

        elif col_id == "#3":
            var = tk.StringVar(value=item.raw_text)
            ent = ttk.Entry(self.tree, textvariable=var)
            ent.place(x=x, y=y, width=w, height=h)
            ent.focus_set()
            ent.select_range(0, tk.END)

            def commit_raw(_e=None) -> None:
                new_val = var.get().strip()
                if new_val:
                    item.raw_text = new_val
                    nom, up, lo = parse_dimension_fields(new_val)
                    if nom:
                        item.nominal = nom
                    if up or lo:
                        item.upper_tol, item.lower_tol = up, lo
                    item.tool = suggest_tool(new_val, item.upper_tol, item.lower_tol)
                self._close_inline_editor()
                self.refresh_tree()
                if self.selected_item_id == item.item_id:
                    self._load_item_to_form(item)
                self.status_var.set(f"泡泡 #{item.number} 原尺寸已更新为：{item.raw_text}")

            ent.bind("<Return>", commit_raw)
            ent.bind("<FocusOut>", commit_raw)
            self._inline_editor = ent

        elif col_id == "#4":
            cur_tol = format_tolerance_text(item.upper_tol, item.lower_tol)
            if cur_tol == "-":
                cur_tol = ""
            var = tk.StringVar(value=cur_tol)
            ent = ttk.Entry(self.tree, textvariable=var)
            ent.place(x=x, y=y, width=w, height=h)
            ent.focus_set()
            ent.select_range(0, tk.END)

            def commit_tol(_e=None) -> None:
                txt = var.get().strip().replace("＋", "+").replace("－", "-")
                if not txt or txt == "-":
                    item.upper_tol, item.lower_tol = "", ""
                elif txt.startswith("±"):
                    v = txt[1:].strip()
                    item.upper_tol, item.lower_tol = f"+{v}", f"-{v}"
                elif "/" in txt:
                    parts = [p.strip() for p in txt.split("/", 1)]
                    item.upper_tol, item.lower_tol = parts[0], parts[1]
                else:
                    item.upper_tol, item.lower_tol = txt, ""
                self._close_inline_editor()
                self.refresh_tree()
                if self.selected_item_id == item.item_id:
                    self._load_item_to_form(item)
                self.status_var.set(f"泡泡 #{item.number} 公差已更新。")

            ent.bind("<Return>", commit_tol)
            ent.bind("<FocusOut>", commit_tol)
            self._inline_editor = ent

    # ------------------------------------------------------------------
    # 模式切换与画布渲染
    # ------------------------------------------------------------------

    def set_mode(self, mode: str) -> None:
        self.mode_var.set(mode)
        self._on_mode_change()

    def _on_mode_change(self) -> None:
        self._clear_box_preview()
        if self.mode_var.get() == "box":
            self.canvas.configure(cursor="crosshair")
            self.status_var.set(f"手动框选模式：框选尺寸即可生成泡泡 #{self._next_number}（按顺序递进，Esc 切回拖动）。")
        else:
            self.canvas.configure(cursor="arrow")
            self.status_var.set("选择/拖动模式：点击泡泡或列表行可选中，拖动泡泡可调整位置。")

    def _clear_box_preview(self) -> None:
        if self._box_rect_id is not None:
            self.canvas.delete(self._box_rect_id)
            self._box_rect_id = None
        self._box_start = None

    def _focus_raw_entry(self) -> None:
        self.entry_raw.focus_set()
        self.entry_raw.select_range(0, tk.END)

    def open_pdf(self) -> None:
        path = filedialog.askopenfilename(
            title="选择 PDF 图纸",
            filetypes=[("PDF 文件", "*.pdf"), ("所有文件", "*.*")],
        )
        if not path:
            return
        try:
            if self.doc is not None:
                self.doc.close()
            self.doc = fitz.open(path)
            self.pdf_path = path
            self.current_page = 0
            self.items.clear()
            self._next_number = 1
            self.selected_item_id = None
            self.refresh_tree()
            self.update_idletasks()
            self.fit_width()
            self.status_var.set(f"已加载：{Path(path).name}（共 {len(self.doc)} 页），当前引擎：{self.engine_var.get()}")
        except Exception as exc:
            messagebox.showerror("打开失败", f"无法打开 PDF 文件：\n{exc}")

    def _schedule_tile_render(self, delay_ms: int = 55) -> None:
        if self._tile_after_id is not None:
            try:
                self.after_cancel(self._tile_after_id)
            except Exception:
                pass
        self._tile_after_id = self.after(delay_ms, self._render_visible_tile)

    def render_page(self) -> None:
        """切换页面或缩放时重建画布滚动域，并按可视区域原寸矢量渲染"""
        if self.doc is None or len(self.doc) == 0:
            return
        page = self.doc[self.current_page]
        pw, ph = page.rect.width, page.rect.height
        self._img_scale = self.zoom

        full_w = max(1, int(round(pw * self.zoom)))
        full_h = max(1, int(round(ph * self.zoom)))

        self.canvas.delete("all")
        self._box_rect_id = None
        self._bg_img_id = None
        self._last_tile_key = None
        self.canvas.configure(scrollregion=(0, 0, full_w, full_h))

        self.page_input_var.set(str(self.current_page + 1))
        self.page_label_var.set(f"/ {len(self.doc)} 页")
        self.zoom_var.set(f"{int(round(self.zoom * 100))}%")

        self._render_visible_tile(force=True)
        self.redraw_overlays()

    def _render_visible_tile(self, force: bool = False) -> None:
        """
        核心：仅按当前可视区域（加缓冲边距）调用 MuPDF 矢量直出，
        即使在 500%~800% 缩放 A0/A1 大图时也保持像素级锐利（不触发整页降分辨率模糊）。
        """
        self._tile_after_id = None
        if self.doc is None or len(self.doc) == 0:
            return
        page = self.doc[self.current_page]
        pw, ph = page.rect.width, page.rect.height
        full_w = max(1, int(round(pw * self.zoom)))
        full_h = max(1, int(round(ph * self.zoom)))

        cw = max(200, self.canvas.winfo_width())
        ch = max(200, self.canvas.winfo_height())

        # 计算当前可视区域（像素坐标），并外扩一定缓冲减少滚动重绘频率
        vx0 = self.canvas.canvasx(0)
        vy0 = self.canvas.canvasy(0)
        pad_px = 180
        tx0 = max(0, int(math.floor(vx0 - pad_px)))
        ty0 = max(0, int(math.floor(vy0 - pad_px)))
        tx1 = min(full_w, int(math.ceil(vx0 + cw + pad_px)))
        ty1 = min(full_h, int(math.ceil(vy0 + ch + pad_px)))
        if tx1 <= tx0 or ty1 <= ty0:
            return

        quality_name = self.quality_var.get()
        tile_key = (self.current_page, round(self.zoom, 4), quality_name, tx0, ty0, tx1, ty1)
        if not force and tile_key == self._last_tile_key:
            return
        self._last_tile_key = tile_key

        clip_pt = fitz.Rect(tx0 / self.zoom, ty0 / self.zoom, tx1 / self.zoom, ty1 / self.zoom)
        target_w = max(1, tx1 - tx0)
        target_h = max(1, ty1 - ty0)

        q_factor = self.QUALITY_LEVELS.get(quality_name, 1.0)
        max_factor = math.sqrt(self.MAX_RENDER_PIXELS / max(1, target_w * target_h))
        eff_factor = max(1.0, min(q_factor, max_factor))
        render_zoom = self.zoom * eff_factor

        mat = fitz.Matrix(render_zoom, render_zoom)
        pix = page.get_pixmap(matrix=mat, clip=clip_pt, colorspace=fitz.csRGB, alpha=False, annots=True)
        img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)

        if eff_factor > 1.01:
            img = img.resize((target_w, target_h), Image.Resampling.LANCZOS)

        if quality_name == "扫描件锐化增强":
            img = img.filter(ImageFilter.UnsharpMask(radius=1.0, percent=135, threshold=3))
            img = ImageEnhance.Contrast(img).enhance(1.12)

        self._tk_img = ImageTk.PhotoImage(img)
        if self._bg_img_id is not None:
            self.canvas.delete(self._bg_img_id)
        self._bg_img_id = self.canvas.create_image(tx0, ty0, anchor="nw", image=self._tk_img, tags=("bg",))
        self.canvas.tag_lower(self._bg_img_id)

    def redraw_overlays(self) -> None:
        self.canvas.delete("overlay")
        if self.doc is None:
            return
        s = self._img_scale
        try:
            r_pt = max(5.0, float(self.radius_var.get()))
        except Exception:
            r_pt = 11.0
        try:
            fs_pt = max(5.0, float(self.fontsize_var.get()))
        except Exception:
            fs_pt = 9.0

        r_px = r_pt * s
        fs_px = max(7, int(round(fs_pt * s)))
        b_style = self.bubble_style_var.get()
        b_color = self.bubble_color_var.get()
        t_color = self.text_color_var.get()
        is_solid = b_style.startswith("实心")

        for it in self.items:
            if it.page_index != self.current_page or not it.selected:
                continue

            is_sel = (it.item_id == self.selected_item_id)
            x0, y0, x1, y1 = [v * s for v in it.bbox]
            bx, by = it.bubble_pos[0] * s, it.bubble_pos[1] * s

            # 数据区域框
            self.canvas.create_rectangle(
                x0, y0, x1, y1,
                outline=SELECTED_RING_HEX if is_sel else b_color,
                width=2.0 if is_sel else 1.2,
                dash=(4, 2) if not is_sel else (),
                tags=("overlay", f"item_{it.item_id}"),
            )

            # 外侧实心三角形 + 引导线 + 数据端三角箭头
            geom = compute_outer_triangle_and_leader(it.bubble_pos, it.bbox, r_pt)
            if geom is not None:
                sp, ep, data_tri, collar_tri = geom
                if collar_tri:
                    self.canvas.create_polygon(
                        [coord * s for pt in collar_tri for coord in pt],
                        fill=b_color, outline=b_color,
                        tags=("overlay", f"item_{it.item_id}"),
                    )
                if data_tri:
                    self.canvas.create_line(
                        sp[0] * s, sp[1] * s, ep[0] * s, ep[1] * s,
                        fill=b_color, width=1.8,
                        tags=("overlay", f"item_{it.item_id}"),
                    )
                    self.canvas.create_polygon(
                        [coord * s for pt in data_tri for coord in pt],
                        fill=b_color, outline=b_color,
                        tags=("overlay", f"item_{it.item_id}"),
                    )

            outline_col = SELECTED_RING_HEX if is_sel else b_color
            fill_col = b_color if is_solid else ""
            outline_w = 2.8 if is_sel else 2.2

            if "圆" in b_style:
                self.canvas.create_oval(
                    bx - r_px, by - r_px, bx + r_px, by + r_px,
                    fill=fill_col, outline=outline_col, width=outline_w,
                    tags=("overlay", "bubble", f"item_{it.item_id}"),
                )
            elif "方框" in b_style:
                self.canvas.create_rectangle(
                    bx - r_px, by - r_px, bx + r_px, by + r_px,
                    fill=fill_col, outline=outline_col, width=outline_w,
                    tags=("overlay", "bubble", f"item_{it.item_id}"),
                )
            else:
                pts = hexagon_points(bx, by, r_px)
                self.canvas.create_polygon(
                    [c for pt in pts for c in pt],
                    fill=fill_col, outline=outline_col, width=outline_w,
                    tags=("overlay", "bubble", f"item_{it.item_id}"),
                )

            self.canvas.create_text(
                bx, by,
                text=str(it.number),
                fill=t_color,
                font=("Arial", fs_px, "bold"),
                tags=("overlay", "bubble", f"item_{it.item_id}"),
            )

    def goto_page(self, index: int) -> None:
        if not self.doc or len(self.doc) == 0:
            return
        clamped = max(0, min(len(self.doc) - 1, index))
        if clamped != self.current_page:
            self.current_page = clamped
            self.render_page()
            if self.show_cur_page_only_var.get():
                self.refresh_tree()

    def last_page(self) -> None:
        if self.doc:
            self.goto_page(len(self.doc) - 1)

    def jump_to_input_page(self) -> None:
        if not self.doc:
            return
        try:
            target = int(self.page_input_var.get().strip()) - 1
            self.goto_page(target)
        except ValueError:
            self.page_input_var.set(str(self.current_page + 1))

    def prev_page(self) -> None:
        if self.doc and self.current_page > 0:
            self.goto_page(self.current_page - 1)

    def next_page(self) -> None:
        if self.doc and self.current_page < len(self.doc) - 1:
            self.goto_page(self.current_page + 1)

    def change_zoom(self, factor: float) -> None:
        if not self.doc:
            return
        self.zoom = max(0.25, min(8.0, self.zoom * factor))
        self.render_page()

    def fit_width(self) -> None:
        if not self.doc:
            return
        page = self.doc[self.current_page]
        cw = max(400, self.canvas.winfo_width() - 24)
        self.zoom = max(0.4, min(4.0, cw / page.rect.width))
        self.render_page()

    def on_ctrl_wheel(self, event: tk.Event) -> None:
        if not self.doc:
            return
        self.change_zoom(1.14 if event.delta > 0 else 0.88)

    def _pan_start(self, event: tk.Event) -> None:
        self.canvas.scan_mark(event.x, event.y)

    def _pan_move(self, event: tk.Event) -> None:
        self.canvas.scan_dragto(event.x, event.y, gain=1)
        self._schedule_tile_render(60)

    # ------------------------------------------------------------------
    # 画布交互：手动框选（顺序递增） & 拖动泡泡
    # ------------------------------------------------------------------

    def _hit_test_bubble(self, cx: float, cy: float) -> Optional[DimensionItem]:
        r_px = float(self.radius_var.get()) * self._img_scale + 5.0
        for it in reversed(self.items):
            if it.page_index != self.current_page or not it.selected:
                continue
            bx = it.bubble_pos[0] * self._img_scale
            by = it.bubble_pos[1] * self._img_scale
            if math.hypot(cx - bx, cy - by) <= r_px:
                return it
        return None

    def _hit_test_box(self, cx: float, cy: float) -> Optional[DimensionItem]:
        s = self._img_scale
        for it in reversed(self.items):
            if it.page_index != self.current_page or not it.selected:
                continue
            x0, y0, x1, y1 = [v * s for v in it.bbox]
            if x0 - 4 <= cx <= x1 + 4 and y0 - 4 <= cy <= y1 + 4:
                return it
        return None

    def on_canvas_press(self, event: tk.Event) -> None:
        if not self.doc:
            return
        self._close_inline_editor()
        cx = self.canvas.canvasx(event.x)
        cy = self.canvas.canvasy(event.y)

        hit_bubble = self._hit_test_bubble(cx, cy)
        if hit_bubble is not None:
            self._dragging_item = hit_bubble
            bx_px = hit_bubble.bubble_pos[0] * self._img_scale
            by_px = hit_bubble.bubble_pos[1] * self._img_scale
            self._drag_offset = (bx_px - cx, by_px - cy)
            self._select_item(hit_bubble.item_id)
            return

        if self.mode_var.get() == "box":
            self._clear_box_preview()
            self._box_start = (cx, cy)
            self._box_rect_id = self.canvas.create_rectangle(
                cx, cy, cx, cy,
                outline=self.bubble_color_var.get(),
                width=2.0,
                dash=(5, 3),
            )
            return

        hit_box = self._hit_test_box(cx, cy)
        if hit_box is not None:
            self._select_item(hit_box.item_id)

    def on_canvas_drag(self, event: tk.Event) -> None:
        if not self.doc:
            return
        cx = self.canvas.canvasx(event.x)
        cy = self.canvas.canvasy(event.y)

        if self._dragging_item is not None:
            page = self.doc[self.current_page]
            new_bx = (cx + self._drag_offset[0]) / self._img_scale
            new_by = (cy + self._drag_offset[1]) / self._img_scale
            new_bx = max(8.0, min(page.rect.width - 8.0, new_bx))
            new_by = max(8.0, min(page.rect.height - 8.0, new_by))
            self._dragging_item.bubble_pos = (new_bx, new_by)
            self.redraw_overlays()
            return

        if self.mode_var.get() == "box" and self._box_start is not None and self._box_rect_id is not None:
            sx, sy = self._box_start
            self.canvas.coords(self._box_rect_id, sx, sy, cx, cy)

    def on_canvas_release(self, event: tk.Event) -> None:
        if self._dragging_item is not None:
            self._dragging_item = None
            return

        if self.mode_var.get() == "box" and self._box_start is not None:
            sx, sy = self._box_start
            ex = self.canvas.canvasx(event.x)
            ey = self.canvas.canvasy(event.y)
            self._clear_box_preview()

            if abs(ex - sx) < 8 or abs(ey - sy) < 8 or self.doc is None:
                return

            page = self.doc[self.current_page]
            x0 = max(0.0, min(sx, ex) / self._img_scale)
            y0 = max(0.0, min(sy, ey) / self._img_scale)
            x1 = min(page.rect.width, max(sx, ex) / self._img_scale)
            y1 = min(page.rect.height, max(sy, ey) / self._img_scale)
            if x1 - x0 < 3 or y1 - y0 < 3:
                return

            self._create_item_sequential(self.current_page, (x0, y0, x1, y1))

    # ------------------------------------------------------------------
    # 多引擎识别调度
    # ------------------------------------------------------------------

    def open_ai_config_dialog(self) -> None:
        dlg = tk.Toplevel(self)
        dlg.title("通用视觉 AI 接口配置（豆包 / Ollama / OpenAI 兼容）")
        dlg.geometry("540x290")
        dlg.resizable(False, False)
        dlg.transient(self)
        dlg.grab_set()

        pad = ttk.Frame(dlg, padding=14)
        pad.pack(fill=tk.BOTH, expand=True)

        ttk.Label(pad, text="快捷预设:").grid(row=0, column=0, sticky="e", padx=(0, 8), pady=6)
        preset_cb = ttk.Combobox(
            pad, textvariable=self.ai_preset_var, values=list(VISION_PRESETS.keys()), state="readonly", width=26
        )
        preset_cb.grid(row=0, column=1, sticky="w", pady=6)

        def on_preset(_e=None) -> None:
            url, mdl = VISION_PRESETS.get(self.ai_preset_var.get(), ("", ""))
            if url:
                self.ai_url_var.set(url)
            if mdl:
                self.ai_model_var.set(mdl)

        preset_cb.bind("<<ComboboxSelected>>", on_preset)

        ttk.Label(pad, text="接口地址:").grid(row=1, column=0, sticky="e", padx=(0, 8), pady=6)
        ttk.Entry(pad, textvariable=self.ai_url_var, width=48).grid(row=1, column=1, sticky="ew", pady=6)

        ttk.Label(pad, text="API Key:").grid(row=2, column=0, sticky="e", padx=(0, 8), pady=6)
        ttk.Entry(pad, textvariable=self.ai_key_var, show="*", width=48).grid(row=2, column=1, sticky="ew", pady=6)

        ttk.Label(pad, text="模型 ID:").grid(row=3, column=0, sticky="e", padx=(0, 8), pady=6)
        ttk.Entry(pad, textvariable=self.ai_model_var, width=48).grid(row=3, column=1, sticky="ew", pady=6)

        hint_lbl = ttk.Label(
            pad,
            text="说明：豆包请在火山方舟填模型/推理接入点 ID；本地 Ollama 可不填 Key；\n"
                 "仅在「手动框选尺寸」时上传裁剪图，保密图纸请继续使用本地原生文字/RapidOCR/Umi-OCR。",
            style="Muted.TLabel",
        )
        hint_lbl.grid(row=4, column=0, columnspan=2, sticky="w", pady=(8, 8))

        test_status = tk.StringVar(value="")
        ttk.Label(pad, textvariable=test_status, style="Muted.TLabel").grid(row=5, column=0, columnspan=2, sticky="w")

        btn_frame = ttk.Frame(pad)
        btn_frame.grid(row=6, column=0, columnspan=2, sticky="ew", pady=(10, 0))

        def test_conn() -> None:
            test_status.set("正在测试连接...")
            url = self.ai_url_var.get().strip()
            if not url.endswith("/chat/completions"):
                url = url.rstrip("/") + "/chat/completions"
            headers = {"Content-Type": "application/json"}
            if self.ai_key_var.get().strip():
                headers["Authorization"] = f"Bearer {self.ai_key_var.get().strip()}"
            payload = {
                "model": self.ai_model_var.get().strip(),
                "messages": [{"role": "user", "content": "回复ok"}],
                "max_tokens": 8,
            }

            def _t() -> None:
                try:
                    r = requests.post(url, headers=headers, json=payload, timeout=12)
                    r.raise_for_status()
                    dlg.after(0, lambda: test_status.set("连接成功！可将识别引擎切换为「视觉 AI (豆包/Ollama)」。"))
                except Exception as exc:
                    dlg.after(0, lambda: test_status.set(f"连接失败：{exc}"))

            threading.Thread(target=_t, daemon=True).start()

        ttk.Button(btn_frame, text="测试连接", command=test_conn).pack(side=tk.LEFT)
        ttk.Button(btn_frame, text="完成", style="Accent.TButton", command=dlg.destroy).pack(side=tk.RIGHT)
        pad.columnconfigure(1, weight=1)

    def _recognize_clip_sync(
        self,
        doc: fitz.Document,
        page_index: int,
        bbox: Tuple[float, float, float, float],
        engine_mode: str,
        api_url: str,
    ) -> Tuple[str, float, str, Optional[Dict[str, str]]]:
        page = doc[page_index]
        pad = 2.5
        clip = fitz.Rect(
            max(0.0, bbox[0] - pad),
            max(0.0, bbox[1] - pad),
            min(page.rect.width, bbox[2] + pad),
            min(page.rect.height, bbox[3] + pad),
        )

        if engine_mode in ("自动 (原生优先)", "仅 PDF 原生文字"):
            txt = extract_native_clip_text(page, clip)
            if txt:
                return txt, 1.0, "原生文字", None
            if engine_mode == "仅 PDF 原生文字":
                return "", 0.0, "手动框选", None, None

        scale = self.crop_ocr_dpi / 72.0
        pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), clip=clip, colorspace=fitz.csRGB, alpha=False)
        png_bytes = pix.tobytes("png")

        if engine_mode == "视觉 AI (豆包/Ollama)":
            ai_res = call_vision_ai_clip(
                self.ai_url_var.get(),
                self.ai_key_var.get(),
                self.ai_model_var.get(),
                png_bytes,
            )
            return ai_res.get("raw_text", ""), 1.0, "视觉AI", ai_res

        if engine_mode == "内置 RapidOCR" or (engine_mode == "自动 (原生优先)" and has_rapid_ocr()):
            blocks = call_rapid_ocr(png_bytes)
            text = " ".join(b["text"] for b in blocks if b.get("text")).strip()
            score = sum(b["score"] for b in blocks) / len(blocks) if blocks else 0.0
            if text or engine_mode == "内置 RapidOCR":
                return text, score, "RapidOCR", None

        if engine_mode in ("自动 (原生优先)", "Umi-OCR 接口") and api_url:
            blocks = call_umi_ocr(api_url, png_bytes, timeout=15)
            text = " ".join(str(b.get("text", "")).strip() for b in blocks if b.get("text")).strip()
            score = sum(float(b.get("score", 1.0)) for b in blocks) / len(blocks) if blocks else 0.0
            return text, score, "Umi-OCR", None

        return "", 0.0, "手动框选"

    def _create_item_sequential(self, page_index: int, bbox: Tuple[float, float, float, float]) -> None:
        if self.doc is None or self.pdf_path is None:
            return
        page = self.doc[page_index]
        bpos = compute_default_bubble_pos(bbox, page.rect.width, page.rect.height)

        assigned_num = self._next_number
        self._next_number += 1

        item = DimensionItem(
            page_index=page_index,
            raw_text="待录入",
            bbox=bbox,
            bubble_pos=bpos,
            number=assigned_num,
            score=1.0,
            tool="游标卡尺",
            source="手动框选",
            item_id=self._next_id,
        )
        self._next_id += 1
        self.items.append(item)
        self.refresh_tree()
        self._select_item(item.item_id)

        if not self.box_recog_var.get():
            self.status_var.set(f"已生成泡泡 #{item.number}（下一号 #{self._next_number}），请填写原尺寸与测量工具。")
            self._focus_raw_entry()
            return

        engine_mode = self.engine_var.get()
        api_url = self.api_var.get().strip()
        item_id = item.item_id
        self.status_var.set(f"已生成泡泡 #{item.number}，正在使用「{engine_mode}」识别...")

        def worker() -> None:
            try:
                doc = fitz.open(self.pdf_path)
                txt, score, used_src, ai_data = self._recognize_clip_sync(doc, page_index, bbox, engine_mode, api_url)
                doc.close()
                self.after(0, lambda: self._apply_clip_result(item_id, txt, score, used_src, ai_data, None))
            except Exception as exc:
                self.after(0, lambda: self._apply_clip_result(item_id, "", 0.0, "手动框选", None, exc))

        threading.Thread(target=worker, daemon=True).start()

    def _apply_clip_result(
        self,
        item_id: int,
        text: str,
        score: float,
        used_src: str,
        ai_data: Optional[Dict[str, str]],
        error: Optional[Exception],
    ) -> None:
        it = self._find_item(item_id)
        if it is None:
            return
        if error is not None or not text:
            hint = f"识别未成功({error})" if error else "未提取到文字"
            self.status_var.set(f"泡泡 #{it.number} 已创建，{hint}，请手动输入原尺寸；下一号 #{self._next_number}。")
            return

        it.raw_text = text
        it.score = score if score > 0 else 1.0
        it.source = f"框选/{used_src}"
        if ai_data and any(ai_data.get(k) for k in ("nominal", "upper_tol", "lower_tol", "tool")):
            nom, up, lo = parse_dimension_fields(text)
            it.nominal = ai_data.get("nominal") or nom
            it.upper_tol = ai_data.get("upper_tol") or up
            it.lower_tol = ai_data.get("lower_tol") or lo
            it.tool = ai_data.get("tool") or suggest_tool(text, it.upper_tol, it.lower_tol)
        else:
            nom, up, lo = parse_dimension_fields(text)
            it.nominal, it.upper_tol, it.lower_tol = nom, up, lo
            it.tool = suggest_tool(text, up, lo)

        self.refresh_tree()
        if self.selected_item_id == item_id:
            self._load_item_to_form(it)
        self.status_var.set(f"泡泡 #{it.number}（{used_src}）识别：{text} | 下一号 #{self._next_number}")

    def run_recognize(self, all_pages: bool = False) -> None:
        if self.doc is None or self.pdf_path is None:
            messagebox.showwarning("未打开图纸", "请先打开 PDF 图纸。")
            return

        engine_mode = self.engine_var.get()
        api_url = self.api_var.get().strip()
        if engine_mode == "视觉 AI (豆包/Ollama)":
            messagebox.showinfo(
                "提示",
                "「视觉 AI (豆包/Ollama)」专为【手动框选尺寸】优化（高精度解析原尺寸、公差和测量工具）。\n\n"
                "整页批量识别请先切换到「自动 (原生优先)」「仅 PDF 原生文字」「内置 RapidOCR」或「Umi-OCR 接口」。",
            )
            return
        if engine_mode == "Umi-OCR 接口" and not api_url:
            messagebox.showwarning("缺少接口地址", "请输入 Umi-OCR HTTP 接口地址。")
            return

        pages = list(range(len(self.doc))) if all_pages else [self.current_page]
        filter_on = self.filter_dim_var.get()

        self.btn_recog_page.configure(state=tk.DISABLED)
        self.btn_recog_all.configure(state=tk.DISABLED)
        self.status_var.set(f"正在使用「{engine_mode}」识别（共 {len(pages)} 页）...")

        def worker() -> None:
            try:
                doc = fitz.open(self.pdf_path)
                new_items: List[DimensionItem] = []

                for p_idx in pages:
                    page = doc[p_idx]
                    extracted: List[Tuple[str, Tuple[float, float, float, float], float, str]] = []

                    if engine_mode in ("自动 (原生优先)", "仅 PDF 原生文字"):
                        for b in extract_native_page_blocks(page):
                            extracted.append((b["text"], b["bbox_pt"], 1.0, "原生文字"))

                    need_ocr = (
                        engine_mode in ("内置 RapidOCR", "Umi-OCR 接口")
                        or (engine_mode == "自动 (原生优先)" and not extracted)
                    )

                    if need_ocr:
                        scale = self.ocr_dpi / 72.0
                        pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), colorspace=fitz.csRGB, alpha=False)
                        png_bytes = pix.tobytes("png")

                        if engine_mode == "内置 RapidOCR" or (engine_mode == "自动 (原生优先)" and has_rapid_ocr()):
                            ocr_blocks = call_rapid_ocr(png_bytes)
                            src_label = "RapidOCR"
                        else:
                            ocr_blocks = call_umi_ocr(api_url, png_bytes, timeout=60)
                            src_label = "Umi-OCR"

                        for blk in ocr_blocks:
                            text = str(blk.get("text", "")).strip()
                            box = blk.get("box", [])
                            if not text or len(box) != 4:
                                continue
                            xs = [p[0] / scale for p in box]
                            ys = [p[1] / scale for p in box]
                            bbox = (min(xs), min(ys), max(xs), max(ys))
                            extracted.append((text, bbox, float(blk.get("score", 1.0)), src_label))

                    for text, bbox, score, src_label in extracted:
                        if filter_on and not looks_like_dimension(text):
                            continue
                        bpos = compute_default_bubble_pos(bbox, page.rect.width, page.rect.height)
                        nom, up, lo = parse_dimension_fields(text)
                        tool = suggest_tool(text, up, lo)
                        new_items.append(DimensionItem(
                            page_index=p_idx,
                            raw_text=text,
                            bbox=bbox,
                            bubble_pos=bpos,
                            score=score,
                            nominal=nom,
                            upper_tol=up,
                            lower_tol=lo,
                            tool=tool,
                            source=src_label,
                        ))

                doc.close()
                self.after(0, lambda: self._on_recognize_done(pages, new_items, engine_mode, None))
            except Exception as exc:
                self.after(0, lambda: self._on_recognize_done(pages, [], engine_mode, exc))

        threading.Thread(target=worker, daemon=True).start()

    def _on_recognize_done(self, pages: List[int], new_items: List[DimensionItem], engine_mode: str, error: Optional[Exception]) -> None:
        self.btn_recog_page.configure(state=tk.NORMAL)
        self.btn_recog_all.configure(state=tk.NORMAL)

        if error is not None:
            self.status_var.set(f"「{engine_mode}」识别失败。")
            messagebox.showerror(
                "识别失败",
                f"当前引擎「{engine_mode}」执行出错：\n\n{error}\n\n"
                "建议：\n• 矢量 CAD PDF 可切换「仅 PDF 原生文字」；\n• 扫描件可安装 RapidOCR 或启动 Umi-OCR 服务。",
            )
            return

        page_set = set(pages)
        self.items = [
            it for it in self.items
            if not (it.page_index in page_set and it.source in ("原生文字", "RapidOCR", "Umi-OCR"))
        ]
        new_items.sort(key=lambda x: (x.page_index, round(x.bbox[1], 1), round(x.bbox[0], 1)))
        for it in new_items:
            it.item_id = self._next_id
            self._next_id += 1
            it.number = self._next_number
            self._next_number += 1
            self.items.append(it)

        self.refresh_tree()
        self.redraw_overlays()
        self.status_var.set(f"识别完成（{engine_mode}）：新增 {len(new_items)} 项，下一编号 #{self._next_number}。")

    # ------------------------------------------------------------------
    # 清单维护
    # ------------------------------------------------------------------

    def add_manual_row(self) -> None:
        if self.doc is None:
            messagebox.showwarning("未打开图纸", "请先打开 PDF 图纸。")
            return
        page = self.doc[self.current_page]
        cx, cy = page.rect.width / 2.0, page.rect.height / 2.0
        item = DimensionItem(
            page_index=self.current_page,
            raw_text="新尺寸",
            bbox=(cx - 24, cy - 8, cx + 24, cy + 8),
            bubble_pos=(cx + 42, cy - 24),
            number=self._next_number,
            tool="游标卡尺",
            source="手动新增",
            item_id=self._next_id,
        )
        self._next_id += 1
        self._next_number += 1
        self.items.append(item)
        self.refresh_tree()
        self._select_item(item.item_id)
        self._focus_raw_entry()

    def renumber_sequential(self) -> None:
        n = 1
        for it in self.items:
            if it.selected:
                it.number = n
                n += 1
        self._next_number = n
        self.refresh_tree()
        self.redraw_overlays()
        self.status_var.set(f"已按当前顺序重排编号 1..{n - 1}，下一个为 #{self._next_number}。")

    def renumber_by_position(self) -> None:
        self.items.sort(key=lambda x: (x.page_index, round(x.bbox[1], 1), round(x.bbox[0], 1)))
        self.renumber_sequential()

    def refresh_tree(self) -> None:
        self._close_inline_editor()
        self.tree.delete(*self.tree.get_children())
        only_cur = self.show_cur_page_only_var.get()
        visible_items = [it for it in self.items if (not only_cur or it.page_index == self.current_page)]
        for idx, it in enumerate(visible_items):
            tol_str = format_tolerance_text(it.upper_tol, it.lower_tol)
            is_manual = it.source.startswith("框选") or it.source.startswith("手动")
            tag = "manual" if is_manual else ("even" if idx % 2 == 0 else "odd")
            self.tree.insert(
                "", tk.END, iid=str(it.item_id),
                values=(f"○ {it.number}", it.page_index + 1, it.raw_text, tol_str, it.tool, it.source),
                tags=(tag,),
            )
        if only_cur and self.doc:
            self.count_label_var.set(f"本页 {len(visible_items)} / 共 {len(self.items)} 项 | 下一个 #{self._next_number}")
        else:
            self.count_label_var.set(f"共 {len(self.items)} 项 | 下一个 #{self._next_number}")
        if self.selected_item_id is not None and self.tree.exists(str(self.selected_item_id)):
            self.tree.selection_set(str(self.selected_item_id))

    def _find_item(self, item_id: Optional[int]) -> Optional[DimensionItem]:
        if item_id is None:
            return None
        for it in self.items:
            if it.item_id == item_id:
                return it
        return None

    def _load_item_to_form(self, it: DimensionItem) -> None:
        self.ed_num_label.set(str(it.number))
        self.ed_raw.set(it.raw_text)
        self.ed_nom.set(it.nominal)
        self.ed_up.set(it.upper_tol)
        self.ed_lo.set(it.lower_tol)
        self.ed_tool.set(it.tool)
        self.ed_note.set(it.note)

    def _select_item(self, item_id: int) -> None:
        self.selected_item_id = item_id
        it = self._find_item(item_id)
        if it is not None:
            self._load_item_to_form(it)
            if self.tree.exists(str(item_id)):
                self.tree.selection_set(str(item_id))
                self.tree.see(str(item_id))
        self.redraw_overlays()

    def on_tree_select(self, _event: tk.Event) -> None:
        sel = self.tree.selection()
        if not sel:
            return
        item_id = int(sel[0])
        it = self._find_item(item_id)
        if it is None:
            return
        self.selected_item_id = item_id
        self._load_item_to_form(it)
        if self.doc is not None and it.page_index != self.current_page:
            self.current_page = it.page_index
            self.render_page()
        else:
            self.redraw_overlays()

    def parse_from_raw_entry(self) -> None:
        raw = self.ed_raw.get().strip()
        if not raw:
            return
        nom, up, lo = parse_dimension_fields(raw)
        if nom:
            self.ed_nom.set(nom)
        self.ed_up.set(up)
        self.ed_lo.set(lo)
        self.ed_tool.set(suggest_tool(raw, up, lo))

    def apply_edit(self) -> None:
        it = self._find_item(self.selected_item_id)
        if it is None:
            messagebox.showinfo("提示", "请先在列表或图纸中选择一个泡泡。")
            return
        it.raw_text = self.ed_raw.get().strip()
        it.nominal = self.ed_nom.get().strip()
        it.upper_tol = self.ed_up.get().strip()
        it.lower_tol = self.ed_lo.get().strip()
        it.tool = self.ed_tool.get().strip() or "游标卡尺"
        it.note = self.ed_note.get().strip()
        self.refresh_tree()
        self.redraw_overlays()
        self.status_var.set(f"已更新泡泡 #{it.number}：{it.raw_text} | {it.tool}")

    def delete_selected(self) -> None:
        if self.selected_item_id is None:
            return
        self.items = [it for it in self.items if it.item_id != self.selected_item_id]
        self.selected_item_id = None
        self.ed_num_label.set("-")
        self.ed_raw.set("")
        self.ed_nom.set("")
        self.ed_up.set("")
        self.ed_lo.set("")
        self.ed_tool.set("游标卡尺")
        self.ed_note.set("")
        self.renumber_sequential()
        self.status_var.set("已删除选中泡泡并按当前顺序重排。")

    def clear_all_items(self) -> None:
        if not self.items:
            return
        if messagebox.askyesno("确认清空", "确定要清空当前全部泡泡记录吗？"):
            self.items.clear()
            self._next_number = 1
            self.selected_item_id = None
            self.refresh_tree()
            self.redraw_overlays()
            self.status_var.set("已清空全部泡泡记录，编号已重置为 #1。")

    # ------------------------------------------------------------------
    # 导出：自定义泡泡 PDF + 金山 WPS 检测单
    # ------------------------------------------------------------------

    def open_last_in_wps(self) -> None:
        if not self.last_xlsx_path or not os.path.isfile(self.last_xlsx_path):
            path = filedialog.askopenfilename(
                title="选择检测单 (.xlsx/.et) 用金山 WPS 打开",
                filetypes=[("表格文件", "*.xlsx *.et *.xls"), ("所有文件", "*.*")],
            )
            if not path:
                return
            self.last_xlsx_path = path

        ok, msg = open_with_wps(self.last_xlsx_path)
        self.status_var.set(msg)
        if not ok:
            messagebox.showwarning("打开提示", msg)

    def export_all(self) -> None:
        if not self.pdf_path or not self.doc:
            messagebox.showwarning("未打开图纸", "请先打开一份 PDF 图纸。")
            return
        if not any(it.selected for it in self.items):
            messagebox.showwarning("无泡泡数据", "请先框选尺寸或使用自动识别。")
            return

        out_dir = filedialog.askdirectory(title="选择输出目录（生成泡泡标注 PDF 和金山 WPS 检测单）")
        if not out_dir:
            return

        stem = Path(self.pdf_path).stem
        ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        out_pdf = os.path.join(out_dir, f"{stem}_气泡标注_{ts}.pdf")
        out_xlsx = os.path.join(out_dir, f"{stem}_WPS检测单_{ts}.xlsx")

        try:
            export_ballooned_pdf(
                self.pdf_path,
                out_pdf,
                self.items,
                bubble_style=self.bubble_style_var.get(),
                bubble_color_hex=self.bubble_color_var.get(),
                text_color_hex=self.text_color_var.get(),
                bubble_radius=float(self.radius_var.get()),
                font_size=float(self.fontsize_var.get()),
            )
            export_wps_inspection_sheet(out_xlsx, self.pdf_path, self.items)
            self.last_xlsx_path = out_xlsx

            wps_msg = ""
            if self.auto_open_wps_var.get():
                _ok, wps_msg = open_with_wps(out_xlsx)

            self.status_var.set(f"导出完成：{Path(out_pdf).name} / {Path(out_xlsx).name} {wps_msg}")
            messagebox.showinfo(
                "导出完成",
                f"已同步生成：\n\n"
                f"1. 气泡标注 PDF：\n{out_pdf}\n\n"
                f"2. 金山 WPS 检测单：\n{out_xlsx}\n\n"
                f"{wps_msg}",
            )
        except Exception as exc:
            messagebox.showerror("导出失败", f"导出过程中发生错误：\n{exc}")


def get_app_dir() -> Path:
    """兼容源码运行与 PyInstaller 打包后的 exe 目录"""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def write_crash_log(context: str, tb_text: str) -> Optional[Path]:
    """将未捕获异常写入程序同目录下的 crash.log，便于排查闪退原因"""
    try:
        log_path = get_app_dir() / "crash.log"
        ts = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with open(log_path, "a", encoding="utf-8") as f:
            f.write(f"\n{'=' * 60}\n[{ts}] {context}\n{tb_text}\n")
        return log_path
    except Exception:
        return None


def _show_fatal_error(title: str, message: str) -> None:
    """在无控制台 exe 模式下也能弹出可读错误提示"""
    try:
        if os.name == "nt":
            ctypes.windll.user32.MessageBoxW(0, message, title, 0x10)
            return
    except Exception:
        pass
    try:
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror(title, message)
        root.destroy()
    except Exception:
        sys.stderr.write(f"{title}: {message}\n")


def install_global_exception_handlers(app: Optional[tk.Tk] = None) -> None:
    """统一捕获主线程、后台线程与 Tkinter 回调异常，防止静默闪退"""
    def _sys_hook(exc_type, exc_value, exc_tb):
        tb_text = "".join(traceback.format_exception(exc_type, exc_value, exc_tb))
        log_path = write_crash_log("未捕获异常 (主线程)", tb_text)
        hint = f"\n\n详细日志已保存至：{log_path}" if log_path else ""
        _show_fatal_error("程序运行异常", f"{exc_type.__name__}: {exc_value}{hint}")

    def _thread_hook(args):
        tb_text = "".join(traceback.format_exception(args.exc_type, args.exc_value, args.exc_traceback))
        log_path = write_crash_log(f"未捕获异常 (线程: {getattr(args.thread, 'name', 'unknown')})", tb_text)
        if app is not None:
            def _notify():
                hint = f"\n\n详细日志：{log_path}" if log_path else ""
                messagebox.showerror("后台任务异常", f"{args.exc_type.__name__}: {args.exc_value}{hint}")
            try:
                app.after(0, _notify)
            except Exception:
                pass

    sys.excepthook = _sys_hook
    if hasattr(threading, "excepthook"):
        threading.excepthook = _thread_hook

    if app is not None:
        def _tk_callback_exc(exc_type, exc_value, exc_tb):
            tb_text = "".join(traceback.format_exception(exc_type, exc_value, exc_tb))
            log_path = write_crash_log("界面事件异常 (Tkinter)", tb_text)
            hint = f"\n\n详细日志：{log_path}" if log_path else ""
            try:
                messagebox.showerror("操作异常", f"发生错误，程序已保持运行：\n{exc_type.__name__}: {exc_value}{hint}")
            except Exception:
                pass
        app.report_callback_exception = _tk_callback_exc


def main() -> None:
    multiprocessing.freeze_support()
    try:
        crash_file = open(get_app_dir() / "native_crash.log", "a", encoding="utf-8")
        faulthandler.enable(file=crash_file)
    except Exception:
        pass

    install_global_exception_handlers(None)
    try:
        enable_hidpi()
        app = DrawingBalloonApp()
        install_global_exception_handlers(app)
        app.mainloop()
    except Exception as exc:
        tb_text = traceback.format_exc()
        log_path = write_crash_log("启动异常", tb_text)
        hint = f"\n\n详细日志已保存至：{log_path}" if log_path else ""
        _show_fatal_error("启动失败", f"程序启动失败：{exc}{hint}")


if __name__ == "__main__":
    main()
