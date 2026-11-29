# -*- coding: utf-8 -*-
"""
办公批处理盒子 v1.0
单文件、免安装、不联网、无广告的本地批量处理工具。

功能：
  图片：批量压缩 / 转格式 / 缩放 / 加文字水印
  Excel：多文件合并 / 多工作表合并 / 按列拆分
  PDF：合并 / 拆分 / 图片转 PDF
  文件：批量重命名（前缀、后缀、替换、序号）

作者：分钟科技 · 方智云 IDC  (idc.fzyidc.cn)
"""

import os
import re
import sys
import queue
import threading
import traceback
from datetime import datetime

APP_NAME = "办公批处理盒子"
APP_VER = "1.0"
APP_VENDOR = "分钟科技 · 方智云 IDC"
APP_SITE = "idc.fzyidc.cn"
APP_SITE_URL = "https://idc.fzyidc.cn"
APP_MAIL = "fenzhong2308@qq.com"
APP_QQ = "3918196635"

IMG_EXT = {".jpg", ".jpeg", ".png", ".bmp", ".webp", ".tif", ".tiff", ".gif"}
XLS_EXT = {".xlsx", ".xlsm"}

# 场景预设：懒人一键出图。key -> 说明文字，value -> 参数
PRESETS = {
    "不预设（自己选）": None,
    "淘宝/拼多多 主图 800×800 白底": dict(size=(800, 800), mode="pad"),
    "淘宝/拼多多 主图 1000×1000 白底": dict(size=(1000, 1000), mode="pad"),
    "淘宝/拼多多 主图 800×800 铺满": dict(size=(800, 800), mode="crop"),
    "朋友圈九宫格 1080×1080 白底": dict(size=(1080, 1080), mode="pad"),
    "微信公众号封面 900×383": dict(size=(900, 383), mode="crop"),
    "微信头像/群头像 400×400": dict(size=(400, 400), mode="crop"),
    "证件照 一寸 295×413": dict(size=(295, 413), mode="pad"),
    "相册整理（长边2000 + 压到70%）": dict(size=None, mode="pad", maxside=2000, quality=70),
    "商品图压缩（不改尺寸，压到75%）": dict(size=None, mode="pad", maxside=99999, quality=75),
}


# ============================================================
# 通用
# ============================================================

def _norm(p):
    """统一路径，处理中文与空格。"""
    return os.path.normpath(os.path.abspath(p))


def _ensure(d):
    d = _norm(d)
    os.makedirs(d, exist_ok=True)
    return d


def list_files(folder, exts):
    out = []
    for root, _dirs, files in os.walk(folder):
        for f in files:
            if os.path.splitext(f)[1].lower() in exts:
                out.append(os.path.join(root, f))
    out.sort()
    return out


def human_size(n):
    for u in ("B", "KB", "MB", "GB"):
        if n < 1024:
            return "%.1f%s" % (n, u)
        n /= 1024.0
    return "%.1fTB" % n


# ============================================================
# 图片批处理
# ============================================================

def _find_font(size):
    cands = [
        r"C:\Windows\Fonts\msyh.ttc",
        r"C:\Windows\Fonts\msyhbd.ttc",
        r"C:\Windows\Fonts\simhei.ttf",
        r"C:\Windows\Fonts\simsun.ttc",
        r"C:\Windows\Fonts\arial.ttf",
    ]
    from PIL import ImageFont
    for c in cands:
        if os.path.exists(c):
            try:
                return ImageFont.truetype(c, size)
            except Exception:
                continue
    return ImageFont.load_default()


def _fit_to(im, size, mode="pad"):
    """把图片统一成固定尺寸。mode: pad=白底补边 / crop=居中裁切铺满。"""
    tw, th = int(size[0]), int(size[1])
    if tw <= 0 or th <= 0:
        return im
    from PIL import Image
    w, h = im.size
    if mode == "crop":
        scale = max(tw / float(w), th / float(h))
        nw, nh = max(1, int(round(w * scale))), max(1, int(round(h * scale)))
        im2 = im.resize((nw, nh), Image.LANCZOS)
        left = (nw - tw) // 2
        top = (nh - th) // 2
        return im2.crop((left, top, left + tw, top + th))
    # pad
    scale = min(tw / float(w), th / float(h))
    nw, nh = max(1, int(round(w * scale))), max(1, int(round(h * scale)))
    im2 = im.resize((nw, nh), Image.LANCZOS)
    bg = "white" if im2.mode in ("RGB", "L") else (255, 255, 255, 255)
    canvas = Image.new("RGBA" if im2.mode == "RGBA" else "RGB", (tw, th), bg)
    canvas.paste(im2, ((tw - nw) // 2, (th - nh) // 2),
                 im2 if im2.mode == "RGBA" else None)
    return canvas


def process_images(folder, outdir=None, do_compress=False, quality=80,
                   do_convert=False, target_fmt="JPEG",
                   do_resize=False, max_side=1920,
                   do_watermark=False, wm_text="", wm_pos="右下",
                   wm_opacity=120, wm_scale=4,
                   target_size=None, fit_mode="pad",
                   overwrite=False, log=print):
    """批量处理图片。返回 (成功数, 失败数)。"""
    from PIL import Image, ImageDraw, ImageOps

    folder = _norm(folder)
    if not os.path.isdir(folder):
        raise ValueError("图片文件夹不存在：%s" % folder)
    files = list_files(folder, IMG_EXT)
    if not files:
        raise ValueError("该文件夹里没有找到图片文件")
    if outdir is None:
        outdir = os.path.join(folder, "_输出")
    outdir = _ensure(outdir)

    fmt_map = {"JPEG": ".jpg", "PNG": ".png", "WEBP": ".webp", "BMP": ".bmp"}
    fmt_ext = fmt_map.get(target_fmt.upper(), ".jpg")

    ok = fail = 0
    used = set()
    total = len(files)
    for i, fp in enumerate(files, 1):
        try:
            with Image.open(fp) as im:
                im = ImageOps.exif_transpose(im)
                # 缩放
                if do_resize and max(im.size) > max_side:
                    im.thumbnail((max_side, max_side), Image.LANCZOS)
                # 统一尺寸（电商主图 / 朋友圈方图）
                if target_size:
                    im = _fit_to(im, target_size, fit_mode)
                # 水印
                if do_watermark and wm_text:
                    im = im.convert("RGBA")
                    layer = Image.new("RGBA", im.size, (255, 255, 255, 0))
                    dr = ImageDraw.Draw(layer)
                    fsize = max(14, min(im.size) // max(2, wm_scale))
                    font = _find_font(fsize)
                    try:
                        box = dr.textbbox((0, 0), wm_text, font=font)
                        tw, th = box[2] - box[0], box[3] - box[1]
                    except Exception:
                        tw, th = len(wm_text) * fsize, fsize
                    pad = max(8, im.size[0] // 60)
                    if wm_pos == "左上":
                        xy = (pad, pad)
                    elif wm_pos == "右上":
                        xy = (im.size[0] - tw - pad, pad)
                    elif wm_pos == "左下":
                        xy = (pad, im.size[1] - th - pad * 2)
                    elif wm_pos == "居中":
                        xy = ((im.size[0] - tw) // 2, (im.size[1] - th) // 2)
                    else:
                        xy = (im.size[0] - tw - pad, im.size[1] - th - pad * 2)
                    dr.text(xy, wm_text, font=font, fill=(255, 255, 255, wm_opacity))
                    base = im.convert("RGB")
                    base.paste(layer, (0, 0), layer)
                    im = base

                # 格式
                src_ext = os.path.splitext(os.path.basename(fp))[1].lower()
                save_fmt = target_fmt.upper() if do_convert else (
                    "JPEG" if src_ext in (".jpg", ".jpeg") else
                    "PNG" if src_ext == ".png" else
                    "WEBP" if src_ext == ".webp" else
                    "BMP" if src_ext == ".bmp" else "PNG")
                out_ext = fmt_ext if do_convert else src_ext
                if out_ext in (".jpg", ".jpeg"):
                    save_fmt = "JPEG"
                    out_ext = ".jpg"
                elif out_ext in (".tif", ".tiff", ".gif"):
                    save_fmt = "PNG"
                    out_ext = ".png"

                name = os.path.splitext(os.path.basename(fp))[0] + out_ext
                dst = os.path.join(outdir, name)
                k = 1
                while dst in used or (os.path.exists(dst) and not overwrite):
                    dst = os.path.join(outdir, "%s(%d)%s" % (
                        os.path.splitext(name)[0], k, out_ext))
                    k += 1
                used.add(dst)

                if save_fmt in ("JPEG", "WEBP") and im.mode not in ("RGB", "L"):
                    im = im.convert("RGB")
                kwargs = {}
                if do_compress or save_fmt == "JPEG":
                    kwargs["quality"] = int(quality)
                    kwargs["optimize"] = True
                if save_fmt == "JPEG":
                    kwargs["progressive"] = True
                    kwargs["subsampling"] = 0 if int(quality) >= 90 else 2
                im.save(dst, save_fmt, **kwargs)
            ok += 1
            if i % 20 == 1 or i == total:
                log("[%d/%d] %s" % (i, total, os.path.basename(fp)))
        except Exception as e:
            fail += 1
            log("!! 失败 %s : %s" % (os.path.basename(fp), e))
    log("图片处理完成：成功 %d，失败 %d，输出目录 %s" % (ok, fail, outdir))
    return ok, fail


# ============================================================
# Excel
# ============================================================

def _read_sheet_rows(path, sheet=None):
    from openpyxl import load_workbook
    wb = load_workbook(path, data_only=True, read_only=True)
    try:
        if sheet is not None:
            if sheet not in wb.sheetnames:
                return []
            ws = wb[sheet]
        else:
            ws = wb[wb.sheetnames[0]]
        rows = []
        for r in ws.iter_rows(values_only=True):
            if r is None:
                continue
            if all(v is None or (isinstance(v, str) and not v.strip()) for v in r):
                continue
            rows.append(list(r))
        return rows
    finally:
        wb.close()


def excel_merge_files(files, outpath, log=print):
    """把多个 Excel 文件的第一个工作表合并成一个（按表头名对齐）。"""
    from openpyxl import Workbook

    files = [_norm(f) for f in files]
    files = [f for f in files if f.lower().endswith(tuple(XLS_EXT))]
    if not files:
        raise ValueError("没有可合并的 .xlsx 文件")

    headers = None
    body = []
    for fp in files:
        rows = _read_sheet_rows(fp)
        if not rows:
            log("跳过空表：%s" % os.path.basename(fp))
            continue
        h = [str(x).strip() if x is not None else "" for x in rows[0]]
        if headers is None:
            headers = h
            body.extend(rows[1:])
        else:
            idx = {}
            for j, name in enumerate(h):
                if name and name in headers:
                    idx[j] = headers.index(name)
            if len(idx) == len(headers) and len(h) == len(headers) and \
               all((h[i] or "") == (headers[i] or "") for i in range(len(h))):
                body.extend(rows[1:])
            else:
                for r in rows[1:]:
                    new = [None] * len(headers)
                    for j, v in enumerate(r):
                        if j in idx:
                            new[idx[j]] = v
                    body.append(new)
        log("已读入：%s（%d 行）" % (os.path.basename(fp), len(rows) - 1))

    if headers is None:
        raise ValueError("所有文件都是空的")

    wb = Workbook(write_only=False)
    ws = wb.active
    ws.title = "合并结果"
    ws.append(headers)
    for r in body:
        ws.append(list(r) + [None] * (len(headers) - len(r)))
    for c in range(1, len(headers) + 1):
        ws.column_dimensions[ws.cell(row=1, column=c).column_letter].width = 16
    ws.freeze_panes = "A2"
    outpath = _norm(outpath)
    _ensure(os.path.dirname(outpath))
    wb.save(outpath)
    log("合并完成：%d 行数据 -> %s" % (len(body), outpath))
    return len(body)


def excel_merge_sheets(path, outpath, skip_first_as_header=True, log=print):
    """把一个文件里的多个工作表纵向合并。"""
    from openpyxl import load_workbook, Workbook
    path = _norm(path)
    wb0 = load_workbook(path, data_only=True, read_only=True)
    names = list(wb0.sheetnames)
    wb0.close()

    headers = None
    body = []
    for nm in names:
        rows = _read_sheet_rows(path, nm)
        if not rows:
            log("跳过空工作表：%s" % nm)
            continue
        if headers is None:
            headers = [str(x).strip() if x is not None else "" for x in rows[0]]
            body.extend(rows[1:] if skip_first_as_header else rows)
        else:
            if skip_first_as_header:
                body.extend(rows[1:])
            else:
                body.extend(rows)
        log("已合并工作表：%s（%d 行）" % (nm, len(rows)))

    if headers is None:
        raise ValueError("该文件没有可用数据")
    wb = Workbook()
    ws = wb.active
    ws.title = "合并结果"
    ws.append(headers)
    for r in body:
        ws.append(list(r) + [None] * (len(headers) - len(r)))
    ws.freeze_panes = "A2"
    outpath = _norm(outpath)
    _ensure(os.path.dirname(outpath))
    wb.save(outpath)
    log("合并完成：%d 个工作表 -> %s" % (len(names), outpath))
    return len(body)


def excel_split_by_column(path, col_index, outdir, log=print):
    """按某一列的值把表拆成多个文件。col_index 从 1 开始。"""
    from openpyxl import Workbook
    path = _norm(path)
    rows = _read_sheet_rows(path)
    if not rows:
        raise ValueError("表格是空的")
    headers = rows[0]
    if col_index < 1 or col_index > len(headers):
        raise ValueError("列号超出范围，该表共 %d 列" % len(headers))

    groups = {}
    for r in rows[1:]:
        key = r[col_index - 1] if col_index - 1 < len(r) else None
        key = str(key).strip() if key is not None else "空值"
        if not key:
            key = "空值"
        groups.setdefault(key, []).append(r)

    outdir = _ensure(outdir)
    n = 0
    for key, rs in groups.items():
        safe = re.sub(r'[\\/:*?"<>|\r\n\t]', "_", key)[:48] or "空值"
        wb = Workbook()
        ws = wb.active
        ws.title = "数据"
        ws.append(headers)
        for r in rs:
            ws.append(list(r) + [None] * (len(headers) - len(r)))
        ws.freeze_panes = "A2"
        fp = os.path.join(outdir, "%s.xlsx" % safe)
        k = 1
        while os.path.exists(fp):
            fp = os.path.join(outdir, "%s_%d.xlsx" % (safe, k))
            k += 1
        wb.save(fp)
        n += 1
    log("拆分完成：%d 个分组 -> %s" % (n, outdir))
    return n


# ============================================================
# PDF
# ============================================================

def pdf_merge(files, outpath, log=print):
    from pypdf import PdfWriter
    files = [_norm(f) for f in files if f.lower().endswith(".pdf")]
    if not files:
        raise ValueError("没有可合并的 PDF")
    w = PdfWriter()
    for fp in files:
        w.append(fp)
        log("已加入：%s" % os.path.basename(fp))
    outpath = _norm(outpath)
    _ensure(os.path.dirname(outpath))
    with open(outpath, "wb") as f:
        w.write(f)
    w.close()
    log("合并完成：%d 个 PDF，共 %d 页 -> %s" % (len(files), len(w.pages) if hasattr(w, 'pages') else 0, outpath))
    return outpath


def pdf_split(path, outdir, pages_per_file=1, log=print):
    from pypdf import PdfReader, PdfWriter
    path = _norm(path)
    r = PdfReader(path)
    total = len(r.pages)
    outdir = _ensure(outdir)
    base = os.path.splitext(os.path.basename(path))[0]
    n = 0
    step = max(1, int(pages_per_file))
    for start in range(0, total, step):
        w = PdfWriter()
        end = min(start + step, total)
        for i in range(start, end):
            w.add_page(r.pages[i])
        fp = os.path.join(outdir, "%s_p%02d-%02d.pdf" % (base, start + 1, end))
        with open(fp, "wb") as f:
            w.write(f)
        n += 1
    log("拆分完成：%d 页 -> %d 个文件 -> %s" % (total, n, outdir))
    return n


def images_to_pdf(images, outpath, log=print):
    from PIL import Image
    imgs = [_norm(p) for p in images if os.path.splitext(p)[1].lower() in IMG_EXT]
    if not imgs:
        raise ValueError("没有可用的图片")
    frames = []
    for p in imgs:
        im = Image.open(p)
        im = im.convert("RGB")
        frames.append(im)
        log("已读入：%s" % os.path.basename(p))
    outpath = _norm(outpath)
    _ensure(os.path.dirname(outpath))
    frames[0].save(outpath, "PDF", save_all=True, append_images=frames[1:], resolution=150.0)
    log("生成 PDF：%d 张图片 -> %s" % (len(frames), outpath))
    return outpath


# ============================================================
# 批量重命名
# ============================================================

def rename_batch(folder, prefix="", suffix="", find="", repl="",
                 numbered=False, start=1, digits=3,
                 ext_filter="", include_sub=False, dry_run=False, log=print):
    folder = _norm(folder)
    if not os.path.isdir(folder):
        raise ValueError("文件夹不存在：%s" % folder)

    exts = set()
    for e in re.split(r"[,，\s]+", (ext_filter or "").strip()):
        e = e.strip().lower()
        if not e:
            continue
        if not e.startswith("."):
            e = "." + e
        exts.add(e)

    files = []
    if include_sub:
        for root, _d, fs in os.walk(folder):
            for f in fs:
                files.append(os.path.join(root, f))
    else:
        for f in os.listdir(folder):
            p = os.path.join(folder, f)
            if os.path.isfile(p):
                files.append(p)
    if exts:
        files = [f for f in files if os.path.splitext(f)[1].lower() in exts]
    files.sort()
    if not files:
        raise ValueError("没有匹配到文件")

    plan = []
    for i, fp in enumerate(files):
        d, name = os.path.split(fp)
        stem, ext = os.path.splitext(name)
        new = stem
        if numbered:
            new = "%s%0*d%s" % (prefix, digits, start + i, suffix)
        else:
            if find:
                new = new.replace(find, repl)
            new = "%s%s%s" % (prefix, new, suffix)
        target = os.path.join(d, new + ext)
        if target != fp:
            plan.append((fp, target))

    done = fail = 0
    used = set(os.path.normcase(p) for p in files)
    for src, dst in plan:
        stem, ext = os.path.splitext(dst)
        k = 1
        cand = dst
        while os.path.normcase(cand) in used and os.path.normcase(cand) != os.path.normcase(src):
            cand = "%s_%d%s" % (stem, k, ext)
            k += 1
        if dry_run:
            log("[预览] %s  ->  %s" % (os.path.basename(src), os.path.basename(cand)))
            done += 1
            continue
        try:
            os.rename(src, cand)
            used.add(os.path.normcase(cand))
            done += 1
        except Exception as e:
            fail += 1
            log("!! 改名失败 %s : %s" % (os.path.basename(src), e))
    log("%s：处理 %d 个，失败 %d" % ("预览完成" if dry_run else "重命名完成", done, fail))
    return done, fail


# ============================================================
# GUI
# ============================================================

def main_gui():
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox

    class App(tk.Tk):
        def __init__(self):
            super().__init__()
            self.title("%s v%s  —  %s  %s" % (APP_NAME, APP_VER, APP_VENDOR, APP_SITE))
            self.geometry("900x820")
            self.minsize(860, 760)
            self.q = queue.Queue()
            self._build()
            self.after(120, self._drain)

        # ---------- 日志 ----------
        def log(self, msg):
            self.q.put(str(msg))

        def _drain(self):
            try:
                while True:
                    m = self.q.get_nowait()
                    self.txt.configure(state="normal")
                    self.txt.insert("end", "%s  %s\n" % (datetime.now().strftime("%H:%M:%S"), m))
                    self.txt.see("end")
                    self.txt.configure(state="disabled")
            except queue.Empty:
                pass
            self.after(120, self._drain)

        def _run(self, fn, *a, **kw):
            def wrap():
                self.btn_run.configure(state="disabled")
                try:
                    fn(*a, **kw)
                except Exception as e:
                    self.log("!! 出错：%s" % e)
                    self.q.put("__TRACE__" + traceback.format_exc())
                finally:
                    self.q.put("__DONE__")
                    self.after(0, lambda: self.btn_run.configure(state="normal"))
            threading.Thread(target=wrap, daemon=True).start()

        # ---------- 布局 ----------
        def _build(self):
            style = ttk.Style(self)
            try:
                style.theme_use("vista")
            except Exception:
                pass

            top = ttk.Frame(self, padding=(10, 8))
            top.pack(fill="x")
            ttk.Label(top, text="%s" % APP_NAME, font=("Microsoft YaHei", 15, "bold")).pack(side="left")
            ttk.Label(top, text="  本地离线 · 免安装 · 批量处理", foreground="#666").pack(side="left")

            nb = ttk.Notebook(self)
            nb.pack(fill="both", expand=True, padx=10, pady=(0, 6))
            self.nb = nb

            self.tab_img = ttk.Frame(nb, padding=10)
            self.tab_xls = ttk.Frame(nb, padding=10)
            self.tab_pdf = ttk.Frame(nb, padding=10)
            self.tab_rn = ttk.Frame(nb, padding=10)
            self.tab_about = ttk.Frame(nb, padding=10)
            nb.add(self.tab_img, text="  图片批处理  ")
            nb.add(self.tab_xls, text="  Excel 批处理  ")
            nb.add(self.tab_pdf, text="  PDF 批处理  ")
            nb.add(self.tab_rn, text="  批量重命名  ")
            nb.add(self.tab_about, text="  关于 / 联系  ")

            self._build_img()
            self._build_xls()
            self._build_pdf()
            self._build_rn()
            self._build_about()

            bottom = ttk.Frame(self, padding=(10, 0, 10, 8))
            bottom.pack(fill="both", expand=False)
            bar = ttk.Frame(bottom)
            bar.pack(fill="x")
            self.btn_run = ttk.Button(bar, text="▶ 开始执行", command=self._on_run, width=16)
            self.btn_run.pack(side="left")
            ttk.Button(bar, text="清空日志", command=self._clear, width=10).pack(side="left", padx=6)
            ttk.Button(bar, text="打开输出目录", command=self._open_out, width=14).pack(side="left")
            ttk.Label(bar, text="结果保存在你选择的位置，不会改动原文件",
                      foreground="#888").pack(side="right")

            self.txt = tk.Text(bottom, height=8, bg="#111", fg="#7CFC9A",
                               insertbackground="#7CFC9A", font=("Consolas", 10),
                               relief="flat", padx=8, pady=6)
            self.txt.pack(fill="both", expand=True, pady=(6, 0))
            self.txt.configure(state="disabled")
            self.log("欢迎使用 %s v%s。选好文件后点「开始执行」。" % (APP_NAME, APP_VER))
            self.log("提示：输出目录默认在源文件夹下的 _输出 子目录，可自行修改。")

        # ---------- 图片 ----------
        def _build_img(self):
            f = self.tab_img
            self.v_img_dir = tk.StringVar()
            self.v_img_out = tk.StringVar()
            self.v_img_compress = tk.BooleanVar(value=True)
            self.v_img_convert = tk.BooleanVar(value=False)
            self.v_img_resize = tk.BooleanVar(value=False)
            self.v_img_wm = tk.BooleanVar(value=False)
            self.v_img_quality = tk.IntVar(value=80)
            self.v_img_fmt = tk.StringVar(value="JPEG")
            self.v_img_maxside = tk.IntVar(value=1920)
            self.v_img_text = tk.StringVar(value="")
            self.v_img_pos = tk.StringVar(value="右下")
            self.v_img_overwrite = tk.BooleanVar(value=False)
            self.v_img_preset = tk.StringVar(value="不预设（自己选）")
            self.v_img_usesize = tk.BooleanVar(value=False)
            self.v_img_w = tk.IntVar(value=800)
            self.v_img_h = tk.IntVar(value=800)
            self.v_img_fit = tk.StringVar(value="白底补边")

            r = 0
            ttk.Label(f, text="图片来源文件夹").grid(row=r, column=0, sticky="w", pady=4)
            ttk.Entry(f, textvariable=self.v_img_dir, width=58).grid(row=r, column=1, sticky="we", padx=4)
            ttk.Button(f, text="浏览…", command=lambda: self._pick_dir(self.v_img_dir)).grid(row=r, column=2)
            r += 1
            ttk.Label(f, text="输出文件夹（可空）").grid(row=r, column=0, sticky="w", pady=4)
            ttk.Entry(f, textvariable=self.v_img_out, width=58).grid(row=r, column=1, sticky="we", padx=4)
            ttk.Button(f, text="浏览…", command=lambda: self._pick_dir(self.v_img_out)).grid(row=r, column=2)

            pre = ttk.LabelFrame(f, text="场景预设（一键出图，会自动填好下面的参数）", padding=8)
            pre.grid(row=r + 1, column=0, columnspan=3, sticky="we", pady=(10, 0))
            cb = ttk.Combobox(pre, textvariable=self.v_img_preset,
                              values=list(PRESETS.keys()), width=42, state="readonly")
            cb.grid(row=0, column=0, sticky="w")
            cb.bind("<<ComboboxSelected>>", lambda e: self._apply_preset())
            ttk.Label(pre, text="   不知道选哪个就选「商品图压缩」或「朋友圈九宫格」",
                      foreground="#888").grid(row=0, column=1, sticky="w")

            box = ttk.LabelFrame(f, text="处理选项（可多选组合，预设会自动勾选）", padding=10)
            box.grid(row=r + 2, column=0, columnspan=3, sticky="we", pady=8)
            ttk.Checkbutton(box, text="压缩体积", variable=self.v_img_compress).grid(row=0, column=0, sticky="w")
            ttk.Scale(box, from_=30, to=100, variable=self.v_img_quality, orient="horizontal",
                      length=150).grid(row=0, column=1, padx=6)
            ttk.Label(box, text="质量").grid(row=0, column=2, sticky="w")
            ttk.Checkbutton(box, text="统一格式", variable=self.v_img_convert).grid(row=1, column=0, sticky="w", pady=4)
            ttk.Combobox(box, textvariable=self.v_img_fmt, values=["JPEG", "PNG", "WEBP"],
                         width=10, state="readonly").grid(row=1, column=1, sticky="w", padx=6)
            ttk.Checkbutton(box, text="限制最大边长", variable=self.v_img_resize).grid(row=2, column=0, sticky="w", pady=4)
            ttk.Spinbox(box, from_=200, to=8000, increment=100, textvariable=self.v_img_maxside,
                        width=12).grid(row=2, column=1, sticky="w", padx=6)
            ttk.Label(box, text="像素").grid(row=2, column=2, sticky="w")
            ttk.Checkbutton(box, text="加文字水印", variable=self.v_img_wm).grid(row=3, column=0, sticky="w", pady=4)
            ttk.Entry(box, textvariable=self.v_img_text, width=20).grid(row=3, column=1, sticky="w", padx=6)
            ttk.Combobox(box, textvariable=self.v_img_pos, values=["右下", "左下", "右上", "左上", "居中"],
                         width=8, state="readonly").grid(row=3, column=2, sticky="w")
            ttk.Checkbutton(box, text="覆盖同名文件（不勾选则自动加序号）",
                            variable=self.v_img_overwrite).grid(row=4, column=0, columnspan=3, sticky="w", pady=4)

            ttk.Checkbutton(box, text="统一成固定尺寸", variable=self.v_img_usesize
                            ).grid(row=5, column=0, sticky="w", pady=4)
            sf = ttk.Frame(box)
            sf.grid(row=5, column=1, columnspan=2, sticky="w")
            ttk.Spinbox(sf, from_=16, to=9999, textvariable=self.v_img_w, width=7).pack(side="left")
            ttk.Label(sf, text=" × ").pack(side="left")
            ttk.Spinbox(sf, from_=16, to=9999, textvariable=self.v_img_h, width=7).pack(side="left")
            ttk.Label(sf, text="  方式").pack(side="left")
            ttk.Combobox(sf, textvariable=self.v_img_fit, values=["白底补边", "居中裁切"],
                         width=10, state="readonly").pack(side="left", padx=4)
            f.columnconfigure(1, weight=1)

        def _apply_preset(self):
            name = self.v_img_preset.get()
            cfg = PRESETS.get(name)
            if not cfg:
                return
            self.v_img_compress.set(True)
            self.v_img_convert.set(False)
            if cfg.get("quality"):
                self.v_img_quality.set(cfg["quality"])
            if cfg.get("maxside"):
                self.v_img_resize.set(cfg["maxside"] < 9000)
                self.v_img_maxside.set(min(cfg["maxside"], 8000))
            if cfg.get("size"):
                self.v_img_usesize.set(True)
                self.v_img_w.set(cfg["size"][0])
                self.v_img_h.set(cfg["size"][1])
                self.v_img_fit.set("白底补边" if cfg.get("mode") == "pad" else "居中裁切")
            else:
                self.v_img_usesize.set(False)
            self.log("已套用预设：%s" % name)

        # ---------- Excel ----------
        def _build_xls(self):
            f = self.tab_xls
            self.lst_xls = tk.Listbox(f, height=7, selectmode="extended")
            self.lst_xls.grid(row=0, column=0, columnspan=3, sticky="we")
            bar = ttk.Frame(f)
            bar.grid(row=1, column=0, columnspan=3, sticky="we", pady=6)
            ttk.Button(bar, text="添加文件…", command=self._xls_add).pack(side="left")
            ttk.Button(bar, text="添加整个文件夹…", command=self._xls_add_dir).pack(side="left", padx=6)
            ttk.Button(bar, text="移除选中", command=self._xls_remove).pack(side="left")
            ttk.Button(bar, text="清空", command=lambda: self.lst_xls.delete(0, "end")).pack(side="left", padx=6)

            self.v_xls_mode = tk.StringVar(value="合并多个文件")
            row = ttk.Frame(f)
            row.grid(row=2, column=0, columnspan=3, sticky="we", pady=4)
            ttk.Label(row, text="模式").pack(side="left")
            cb = ttk.Combobox(row, textvariable=self.v_xls_mode, width=18, state="readonly",
                              values=["合并多个文件", "合并单个文件的多个工作表", "按列拆分为多个文件"])
            cb.pack(side="left", padx=6)
            cb.bind("<<ComboboxSelected>>", lambda e: self._xls_mode_changed())
            ttk.Label(row, text="   拆分行号(1起，仅拆分模式)").pack(side="left")
            self.v_xls_col = tk.IntVar(value=1)
            self.sp_col = ttk.Spinbox(row, from_=1, to=99, textvariable=self.v_xls_col, width=6)
            self.sp_col.pack(side="left", padx=4)

            self.v_xls_out = tk.StringVar()
            ttk.Label(f, text="输出位置").grid(row=3, column=0, sticky="w", pady=6)
            ttk.Entry(f, textvariable=self.v_xls_out, width=56).grid(row=3, column=1, sticky="we", padx=4)
            ttk.Button(f, text="另存为…", command=self._xls_pick_out).grid(row=3, column=2)
            f.columnconfigure(1, weight=1)
            self.lbl_xls_hint = ttk.Label(
                f, foreground="#888",
                text="说明：合并时会自动按表头名称对齐列，表头不同也能合并；拆分时按你指定列的不同取值生成多个 xlsx。")
            self.lbl_xls_hint.grid(row=4, column=0, columnspan=3, sticky="w", pady=8)

        def _xls_mode_changed(self):
            m = self.v_xls_mode.get()
            self.sp_col.configure(state="normal" if m == "按列拆分为多个文件" else "disabled")

        def _xls_add(self):
            fs = filedialog.askopenfilenames(
                title="选择 Excel 文件",
                filetypes=[("Excel 文件", "*.xlsx *.xlsm"), ("所有文件", "*.*")])
            for p in fs:
                self.lst_xls.insert("end", p)

        def _xls_add_dir(self):
            d = filedialog.askdirectory(title="选择包含 Excel 的文件夹")
            if not d:
                return
            for p in list_files(d, XLS_EXT):
                if p not in self.lst_xls.get(0, "end"):
                    self.lst_xls.insert("end", p)

        def _xls_remove(self):
            for i in reversed(self.lst_xls.curselection()):
                self.lst_xls.delete(i)

        def _xls_pick_out(self):
            if self.v_xls_mode.get() == "按列拆分为多个文件":
                d = filedialog.askdirectory(title="选择拆分结果输出文件夹")
                if d:
                    self.v_xls_out.set(d)
            else:
                p = filedialog.asksaveasfilename(title="另存为", defaultextension=".xlsx",
                                                 filetypes=[("Excel 文件", "*.xlsx")])
                if p:
                    self.v_xls_out.set(p)

        # ---------- PDF ----------
        def _build_pdf(self):
            f = self.tab_pdf
            self.lst_pdf = tk.Listbox(f, height=8, selectmode="extended")
            self.lst_pdf.grid(row=0, column=0, columnspan=3, sticky="we")
            bar = ttk.Frame(f)
            bar.grid(row=1, column=0, columnspan=3, sticky="we", pady=6)
            ttk.Button(bar, text="添加 PDF…", command=self._pdf_add).pack(side="left")
            ttk.Button(bar, text="添加文件夹…", command=self._pdf_add_dir).pack(side="left", padx=6)
            ttk.Button(bar, text="添加图片…", command=self._pdf_add_img).pack(side="left")
            ttk.Button(bar, text="清空", command=lambda: self.lst_pdf.delete(0, "end")).pack(side="left", padx=6)

            row = ttk.Frame(f)
            row.grid(row=2, column=0, columnspan=3, sticky="we", pady=4)
            self.v_pdf_mode = tk.StringVar(value="合并为一个 PDF")
            ttk.Label(row, text="模式").pack(side="left")
            cb = ttk.Combobox(row, textvariable=self.v_pdf_mode, width=20, state="readonly",
                              values=["合并为一个 PDF", "拆分 PDF（每 N 页一个）", "图片合成 PDF"])
            cb.pack(side="left", padx=6)
            ttk.Label(row, text="   每几页一个文件").pack(side="left")
            self.v_pdf_n = tk.IntVar(value=1)
            ttk.Spinbox(row, from_=1, to=999, textvariable=self.v_pdf_n, width=6).pack(side="left", padx=4)

            self.v_pdf_out = tk.StringVar()
            ttk.Label(f, text="输出位置").grid(row=3, column=0, sticky="w", pady=6)
            ttk.Entry(f, textvariable=self.v_pdf_out, width=56).grid(row=3, column=1, sticky="we", padx=4)
            ttk.Button(f, text="选择…", command=self._pdf_pick_out).grid(row=3, column=2)
            f.columnconfigure(1, weight=1)
            ttk.Label(f, foreground="#888",
                      text="说明：拆分模式只处理列表里的第 1 个 PDF；输出位置留空则自动放在源文件旁的 _输出 目录。"
                      ).grid(row=4, column=0, columnspan=3, sticky="w", pady=8)

        def _pdf_add(self):
            fs = filedialog.askopenfilenames(title="选择 PDF", filetypes=[("PDF", "*.pdf")])
            for p in fs:
                self.lst_pdf.insert("end", p)

        def _pdf_add_dir(self):
            d = filedialog.askdirectory(title="选择包含 PDF 的文件夹")
            if not d:
                return
            for p in list_files(d, {".pdf"}):
                if p not in self.lst_pdf.get(0, "end"):
                    self.lst_pdf.insert("end", p)

        def _pdf_add_img(self):
            fs = filedialog.askopenfilenames(
                title="选择图片",
                filetypes=[("图片", "*.jpg *.jpeg *.png *.bmp *.webp")])
            for p in fs:
                self.lst_pdf.insert("end", p)

        def _pdf_pick_out(self):
            if self.v_pdf_mode.get() == "拆分 PDF（每 N 页一个）":
                d = filedialog.askdirectory(title="拆分结果输出文件夹")
                if d:
                    self.v_pdf_out.set(d)
            else:
                p = filedialog.asksaveasfilename(title="另存为", defaultextension=".pdf",
                                                 filetypes=[("PDF", "*.pdf")])
                if p:
                    self.v_pdf_out.set(p)

        # ---------- 重命名 ----------
        def _build_rn(self):
            f = self.tab_rn
            self.v_rn_dir = tk.StringVar()
            self.v_rn_prefix = tk.StringVar()
            self.v_rn_suffix = tk.StringVar()
            self.v_rn_find = tk.StringVar()
            self.v_rn_repl = tk.StringVar()
            self.v_rn_ext = tk.StringVar()
            self.v_rn_numbered = tk.BooleanVar(value=True)
            self.v_rn_sub = tk.BooleanVar(value=False)
            self.v_rn_start = tk.IntVar(value=1)
            self.v_rn_digits = tk.IntVar(value=3)

            ttk.Label(f, text="目标文件夹").grid(row=0, column=0, sticky="w", pady=4)
            ttk.Entry(f, textvariable=self.v_rn_dir, width=58).grid(row=0, column=1, sticky="we", padx=4)
            ttk.Button(f, text="浏览…", command=lambda: self._pick_dir(self.v_rn_dir)).grid(row=0, column=2)

            box = ttk.LabelFrame(f, text="命名规则", padding=10)
            box.grid(row=1, column=0, columnspan=3, sticky="we", pady=10)
            ttk.Label(box, text="前缀").grid(row=0, column=0, sticky="w")
            ttk.Entry(box, textvariable=self.v_rn_prefix, width=16).grid(row=0, column=1, sticky="w", padx=4)
            ttk.Label(box, text="后缀").grid(row=0, column=2, sticky="w", padx=(12, 0))
            ttk.Entry(box, textvariable=self.v_rn_suffix, width=16).grid(row=0, column=3, sticky="w", padx=4)
            ttk.Label(box, text="查找").grid(row=1, column=0, sticky="w", pady=4)
            ttk.Entry(box, textvariable=self.v_rn_find, width=16).grid(row=1, column=1, sticky="w", padx=4)
            ttk.Label(box, text="替换为").grid(row=1, column=2, sticky="w", padx=(12, 0))
            ttk.Entry(box, textvariable=self.v_rn_repl, width=16).grid(row=1, column=3, sticky="w", padx=4)
            ttk.Checkbutton(box, text="加连续序号（如 产品_001）", variable=self.v_rn_numbered
                            ).grid(row=2, column=0, columnspan=2, sticky="w", pady=4)
            ttk.Label(box, text="起始").grid(row=2, column=2, sticky="e")
            ttk.Spinbox(box, from_=0, to=99999, textvariable=self.v_rn_start, width=8
                        ).grid(row=2, column=3, sticky="w", padx=4)
            ttk.Checkbutton(box, text="包含子文件夹", variable=self.v_rn_sub
                            ).grid(row=3, column=0, columnspan=2, sticky="w")
            ttk.Label(box, text="位数").grid(row=3, column=2, sticky="e")
            ttk.Spinbox(box, from_=1, to=8, textvariable=self.v_rn_digits, width=8
                        ).grid(row=3, column=3, sticky="w", padx=4)
            ttk.Label(box, text="只处理这些扩展名（逗号分隔，空=全部）").grid(row=4, column=0, columnspan=2, sticky="w", pady=(8, 0))
            ttk.Entry(box, textvariable=self.v_rn_ext, width=24).grid(row=4, column=3, sticky="w", padx=4, pady=(8, 0))
            f.columnconfigure(1, weight=1)
            ttk.Label(f, foreground="#888",
                      text="安全提示：执行前会把将要改成的名字写入日志，确认无误再关窗口。"
                      ).grid(row=2, column=0, columnspan=3, sticky="w", pady=8)

        # ---------- 广告 / 联系 ----------
        def _copy(self, text, what):
            try:
                self.clipboard_clear()
                self.clipboard_append(text)
                self.log("已复制%s：%s" % (what, text))
            except Exception as e:
                self.log("复制失败：%s" % e)

        def _open_site(self):
            import webbrowser
            webbrowser.open(APP_SITE_URL)

        def _build_about(self):
            try:
                self.tab_about.configure(padding=0)
            except Exception:
                pass
            f = tk.Frame(self.tab_about, bg="#FFFFFF")
            f.pack(fill="both", expand=True)

            # ---- 顶部品牌条 ----
            band = tk.Frame(f, bg="#0F172A", height=104)
            band.pack(fill="x")
            band.pack_propagate(False)
            left_box = tk.Frame(band, bg="#0F172A")
            left_box.pack(side="left", padx=22, pady=14)
            tk.Label(left_box, text="方智云 IDC", bg="#0F172A", fg="#FFFFFF",
                     font=("Microsoft YaHei", 22, "bold")).pack(anchor="w")
            tk.Label(left_box, text=APP_VENDOR + "  ·  云服务器 / 虚拟主机 / 域名 / 托管",
                     bg="#0F172A", fg="#94A3B8",
                     font=("Microsoft YaHei", 10)).pack(anchor="w")
            right_box = tk.Frame(band, bg="#0F172A")
            right_box.pack(side="right", padx=22)
            tk.Label(right_box, text=APP_SITE, bg="#0F172A", fg="#7DD3FC",
                     font=("Consolas", 15, "bold")).pack(anchor="e")
            tk.Button(right_box, text="打开官网 →", command=self._open_site,
                      bg="#2563EB", fg="white", relief="flat",
                      activebackground="#1D4ED8", activeforeground="white",
                      bd=0, padx=14, pady=5, cursor="hand2",
                      font=("Microsoft YaHei", 10, "bold")).pack(anchor="e", pady=(6, 0))

            body = tk.Frame(f, bg="#F6F8FB")
            body.pack(fill="both", expand=True)
            body.columnconfigure(0, weight=3)
            body.columnconfigure(1, weight=2)
            body.rowconfigure(0, weight=1)

            # ---- 左：服务 ----
            card1 = tk.Frame(body, bg="#FFFFFF", highlightbackground="#E5E9F0",
                             highlightthickness=1)
            card1.grid(row=0, column=0, sticky="nsew", padx=(14, 7), pady=14)
            tk.Label(card1, text="我们能提供", bg="#FFFFFF", fg="#0F172A",
                     font=("Microsoft YaHei", 13, "bold")).pack(anchor="w", padx=16, pady=(14, 4))
            tk.Label(card1, text="需要买服务器 / 建站 / 上云，直接找我们，报「办公批处理盒子」有优惠。",
                     bg="#FFFFFF", fg="#64748B", font=("Microsoft YaHei", 9)
                     ).pack(anchor="w", padx=16, pady=(0, 8))
            services = [
                ("云服务器 / 弹性云主机", "独立 IP、可装 Windows，跑程序、挂网站都行"),
                ("虚拟主机 / 建站空间", "便宜、开箱即用，个人站和小店够用"),
                ("域名注册与解析", "注册、转入、解析、备案协助"),
                ("SSL 证书", "让网站变 https，浏览器不报不安全"),
                ("服务器托管 / 机柜", "自有设备托管，带宽按需"),
                ("企业邮箱", "用自己域名做邮箱，比 QQ 邮箱正规"),
            ]
            for name, desc in services:
                row = tk.Frame(card1, bg="#FFFFFF")
                row.pack(fill="x", padx=16, pady=3)
                tk.Label(row, text="●", bg="#FFFFFF", fg="#2563EB",
                         font=("Microsoft YaHei", 9)).pack(side="left")
                tk.Label(row, text=" " + name, bg="#FFFFFF", fg="#0F172A",
                         font=("Microsoft YaHei", 10, "bold")).pack(side="left")
                tk.Label(row, text="  " + desc, bg="#FFFFFF", fg="#94A3B8",
                         font=("Microsoft YaHei", 9)).pack(side="left")

            btnrow = tk.Frame(card1, bg="#FFFFFF")
            btnrow.pack(fill="x", padx=16, pady=(10, 14))
            ttk.Button(btnrow, text="打开官网 idc.fzyidc.cn", command=self._open_site
                       ).pack(side="left")
            ttk.Button(btnrow, text="复制网址", width=10,
                       command=lambda: self._copy(APP_SITE, "网址")).pack(side="left", padx=8)

            # ---- 右：联系 / 定制 ----
            card2 = tk.Frame(body, bg="#FFFFFF", highlightbackground="#E5E9F0",
                             highlightthickness=1)
            card2.grid(row=0, column=1, sticky="nsew", padx=(7, 14), pady=14)
            tk.Label(card2, text="联系 / 定制", bg="#FFFFFF", fg="#0F172A",
                     font=("Microsoft YaHei", 13, "bold")).pack(anchor="w", padx=16, pady=(14, 6))

            for label, value, what in (("邮箱", APP_MAIL, "邮箱"), ("QQ", APP_QQ, "QQ号")):
                box = tk.Frame(card2, bg="#F8FAFC", highlightbackground="#E5E9F0",
                               highlightthickness=1)
                box.pack(fill="x", padx=16, pady=4)
                tk.Label(box, text=label, bg="#F8FAFC", fg="#64748B",
                         font=("Microsoft YaHei", 9)).pack(anchor="w", padx=10, pady=(6, 0))
                line = tk.Frame(box, bg="#F8FAFC")
                line.pack(fill="x", padx=10, pady=(0, 6))
                tk.Label(line, text=value, bg="#F8FAFC", fg="#0F172A",
                         font=("Consolas", 11, "bold")).pack(side="left")
                tk.Button(line, text="复制", command=lambda v=value, w=what: self._copy(v, w),
                          bg="#E2E8F0", fg="#0F172A", relief="flat", bd=0,
                          padx=8, cursor="hand2",
                          font=("Microsoft YaHei", 9)).pack(side="right")

            tk.Label(card2, text="可以找我做：", bg="#FFFFFF", fg="#0F172A",
                     font=("Microsoft YaHei", 10, "bold")).pack(anchor="w", padx=16, pady=(12, 2))
            for s in ("给这个工具加功能 / 改界面",
                      "批量代处理图片、表格、PDF",
                      "定制小程序、脚本、自动化工具",
                      "云服务器选型、建站、备案咨询"):
                tk.Label(card2, text="· " + s, bg="#FFFFFF", fg="#475569",
                         font=("Microsoft YaHei", 9)).pack(anchor="w", padx=20, pady=1)

            tk.Frame(card2, bg="#E5E9F0", height=1).pack(fill="x", padx=16, pady=(12, 8))
            tk.Label(card2, text="本软件完全免费，可随意复制传播，\n不需要注册、不联网、不收任何费用。",
                     bg="#FFFFFF", fg="#64748B", justify="left",
                     font=("Microsoft YaHei", 9)).pack(anchor="w", padx=16)
            tk.Label(card2, text="觉得好用，帮我们转发一下就行。", bg="#FFFFFF", fg="#2563EB",
                     font=("Microsoft YaHei", 9, "bold")).pack(anchor="w", padx=16, pady=(4, 14))

        # ---------- 公共 ----------
        def _pick_dir(self, var):
            d = filedialog.askdirectory()
            if d:
                var.set(d)

        def _clear(self):
            self.txt.configure(state="normal")
            self.txt.delete("1.0", "end")
            self.txt.configure(state="disabled")

        def _last_out(self):
            return getattr(self, "_out_dir", os.getcwd())

        def _open_out(self):
            d = self._last_out()
            if os.path.isdir(d):
                os.startfile(d)
            else:
                messagebox.showinfo("提示", "还没有输出目录，先执行一次任务吧。")

        def _on_run(self):
            idx = self.nb.index(self.nb.select())
            if idx == 4:
                messagebox.showinfo("提示",
                                    "这是广告和联系页，没有任务要执行。\n\n"
                                    "需要处理文件，请切到「图片 / Excel / PDF / 重命名」标签。\n"
                                    "需要买云服务器、建站、域名，点上方的「打开官网」。\n"
                                    "需要定制功能或代做，用右边的邮箱 / QQ 找我们。")
                return
            try:
                if idx == 0:
                    self._run_img()
                elif idx == 1:
                    self._run_xls()
                elif idx == 2:
                    self._run_pdf()
                else:
                    self._run_rn()
            except ValueError as e:
                messagebox.showwarning("参数不足", str(e))

        def _run_img(self):
            d = self.v_img_dir.get().strip()
            if not d:
                raise ValueError("请先选择图片文件夹")
            out = self.v_img_out.get().strip() or None
            self._out_dir = out or os.path.join(d, "_输出")
            self.log("—— 开始处理图片 ——")
            tsize = None
            if self.v_img_usesize.get():
                tsize = (int(self.v_img_w.get()), int(self.v_img_h.get()))
            fit = "crop" if self.v_img_fit.get() == "居中裁切" else "pad"
            self._run(process_images,
                      folder=d, outdir=out,
                      do_compress=self.v_img_compress.get(),
                      quality=int(self.v_img_quality.get()),
                      do_convert=self.v_img_convert.get(),
                      target_fmt=self.v_img_fmt.get(),
                      do_resize=self.v_img_resize.get(),
                      max_side=int(self.v_img_maxside.get()),
                      do_watermark=self.v_img_wm.get(),
                      wm_text=self.v_img_text.get().strip(),
                      wm_pos=self.v_img_pos.get(),
                      wm_opacity=130, wm_scale=4,
                      target_size=tsize, fit_mode=fit,
                      overwrite=self.v_img_overwrite.get(),
                      log=self.log)

        def _run_xls(self):
            items = list(self.lst_xls.get(0, "end"))
            if not items:
                raise ValueError("请先添加 Excel 文件")
            mode = self.v_xls_mode.get()
            out = self.v_xls_out.get().strip()
            self.log("—— 开始处理 Excel ——")
            if mode == "合并多个文件":
                if len(items) < 2:
                    raise ValueError("合并至少需要 2 个文件")
                if not out:
                    out = os.path.join(os.path.dirname(items[0]),
                                       "合并结果_%s.xlsx" % datetime.now().strftime("%m%d%H%M"))
                self._out_dir = os.path.dirname(out)
                self._run(excel_merge_files, items, out, self.log)
            elif mode == "合并单个文件的多个工作表":
                if len(items) != 1:
                    raise ValueError("这个模式只需添加 1 个文件")
                if not out:
                    out = os.path.join(os.path.dirname(items[0]),
                                       "工作表合并_%s.xlsx" % datetime.now().strftime("%m%d%H%M"))
                self._out_dir = os.path.dirname(out)
                self._run(excel_merge_sheets, items[0], out, True, self.log)
            else:
                if not out:
                    out = os.path.join(os.path.dirname(items[0]), "_拆分结果")
                self._out_dir = out
                for p in items:
                    self._run(excel_split_by_column, p, int(self.v_xls_col.get()), out, self.log)

        def _run_pdf(self):
            items = list(self.lst_pdf.get(0, "end"))
            if not items:
                raise ValueError("请先添加文件")
            mode = self.v_pdf_mode.get()
            out = self.v_pdf_out.get().strip()
            self.log("—— 开始处理 PDF ——")
            if mode == "合并为一个 PDF":
                pdfs = [p for p in items if p.lower().endswith(".pdf")]
                if len(pdfs) < 2:
                    raise ValueError("合并至少需要 2 个 PDF")
                if not out:
                    out = os.path.join(os.path.dirname(pdfs[0]),
                                       "合并_%s.pdf" % datetime.now().strftime("%m%d%H%M"))
                self._out_dir = os.path.dirname(out)
                self._run(pdf_merge, pdfs, out, self.log)
            elif mode == "拆分 PDF（每 N 页一个）":
                pdfs = [p for p in items if p.lower().endswith(".pdf")]
                if not pdfs:
                    raise ValueError("请添加 1 个 PDF")
                if not out:
                    out = os.path.join(os.path.dirname(pdfs[0]), "_拆分结果")
                self._out_dir = out
                self._run(pdf_split, pdfs[0], out, int(self.v_pdf_n.get()), self.log)
            else:
                imgs = [p for p in items if os.path.splitext(p)[1].lower() in IMG_EXT]
                if not imgs:
                    raise ValueError("请添加图片")
                if not out:
                    out = os.path.join(os.path.dirname(imgs[0]),
                                       "图片合成_%s.pdf" % datetime.now().strftime("%m%d%H%M"))
                self._out_dir = os.path.dirname(out)
                self._run(images_to_pdf, imgs, out, self.log)

        def _run_rn(self):
            d = self.v_rn_dir.get().strip()
            if not d:
                raise ValueError("请先选择文件夹")
            self._out_dir = d
            self.log("—— 开始重命名 ——")
            self._run(rename_batch, d, self.v_rn_prefix.get(), self.v_rn_suffix.get(),
                      self.v_rn_find.get(), self.v_rn_repl.get(),
                      self.v_rn_numbered.get(), int(self.v_rn_start.get()),
                      int(self.v_rn_digits.get()), self.v_rn_ext.get(),
                      self.v_rn_sub.get(), False, self.log)

    app = App()
    app.mainloop()
    return app


def frozen_selftest():
    """打包后自检：验证 exe 内的 Pillow / openpyxl / pypdf 是否都能正常工作。"""
    import tempfile
    import shutil
    log_path = os.path.join(tempfile.gettempdir(), "bb_frozen_test.log")
    out = []

    def L(m):
        out.append(str(m))

    ok = 0
    bad = 0
    tmp = tempfile.mkdtemp(prefix="bbfrozen_")
    try:
        # 图片
        from PIL import Image
        src = os.path.join(tmp, "img")
        os.makedirs(src)
        for i in range(3):
            Image.new("RGB", (1200, 800), (30 * i + 40, 100, 180)).save(
                os.path.join(src, "图_%d.jpg" % i))
        a, b = process_images(src, target_size=(800, 800), fit_mode="pad",
                              do_compress=True, quality=80, log=L)
        im = Image.open(os.path.join(src, "_输出", "图_0.jpg"))
        assert a == 3 and b == 0 and im.size == (800, 800), (a, b, im.size)
        L("[OK] 图片：3 张 -> 800x800")
        ok += 1

        # Excel
        from openpyxl import Workbook
        xdir = os.path.join(tmp, "xls")
        os.makedirs(xdir)
        for i in range(2):
            wb = Workbook()
            ws = wb.active
            ws.append(["名称", "数量"])
            ws.append(["甲%d" % i, i + 1])
            wb.save(os.path.join(xdir, "表_%d.xlsx" % i))
        xout = os.path.join(tmp, "合并.xlsx")
        n = excel_merge_files([os.path.join(xdir, f) for f in os.listdir(xdir)], xout, log=L)
        assert n == 2, n
        L("[OK] Excel：2 个表合并 2 行")
        ok += 1

        # PDF
        from pypdf import PdfWriter, PdfReader
        pdfs = []
        for k in range(2):
            w = PdfWriter()
            w.add_blank_page(width=595, height=842)
            p = os.path.join(tmp, "p_%d.pdf" % k)
            with open(p, "wb") as f:
                w.write(f)
            pdfs.append(p)
        pout = os.path.join(tmp, "合并.pdf")
        pdf_merge(pdfs, pout, log=L)
        assert len(PdfReader(pout).pages) == 2
        L("[OK] PDF：2 个合成 2 页")
        ok += 1

        # 重命名
        rdir = os.path.join(tmp, "rn")
        os.makedirs(rdir)
        for nm in ("a.txt", "b.txt"):
            open(os.path.join(rdir, nm), "w").write("x")
        rename_batch(rdir, prefix="客户_", numbered=True, start=1, digits=2,
                     ext_filter="txt", log=L)
        got = sorted(os.listdir(rdir))
        assert got == ["客户_01.txt", "客户_02.txt"], got
        L("[OK] 重命名：a/b -> 客户_01/02")
        ok += 1
    except Exception as e:
        bad += 1
        L("[FAIL] %s" % e)
        L(traceback.format_exc())
    finally:
        shutil.rmtree(tmp, ignore_errors=True)

    L("RESULT: ok=%d fail=%d" % (ok, bad))
    with open(log_path, "w", encoding="utf-8") as f:
        f.write("\n".join(out))
    return 0 if bad == 0 and ok == 4 else 1


if __name__ == "__main__":
    if "--selftest" in sys.argv:
        print("selftest ok")
    elif "--frozen-selftest" in sys.argv:
        sys.exit(frozen_selftest())
    else:
        main_gui()