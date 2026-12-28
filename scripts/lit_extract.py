#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
lit_extract.py —— 心理学文献阅读 skill 的素材抽取器

把一篇文献拆成精读需要的全部素材：正文、图表、元数据。

子命令
------
  check                              自检依赖，缺什么给什么安装命令
  extract <文献> [--out DIR]          抽取正文 / 内嵌图片 / docx 表格 / 元数据
  figures <pdf>                      列出 PDF 内嵌位图（页、尺寸、位置），判断能否直接抠原图
  locate  <pdf> <文字>                查这段文字在第几页什么位置（找截取锚点用）
  crop    <pdf> --out X.png ...       截取图/表区域（页码可自动定位）

设计原则
--------
1. 先便宜后昂贵：有文字层就不 OCR；能抠内嵌原图就不渲染。
2. 从不静默失败：拿不到的东西写进 _抽取报告.md，让精读环节知道缺什么。
3. 只抽取不解读：本脚本不对文献内容做任何判断。
"""

import argparse
import io
import json
import os
import re
import shutil
import subprocess
import sys
import zipfile
from datetime import datetime
from pathlib import Path

# Windows 控制台默认 GBK，中文输出会乱码 —— 强制 UTF-8
try:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

IMG_EXT = (".png", ".jpg", ".jpeg", ".webp", ".tif", ".tiff", ".bmp", ".gif")


# ---------------------------------------------------------------- 依赖探测

def _has(mod):
    try:
        __import__(mod)
        return True
    except Exception:
        return False


# 这些工具常装在非 PATH 位置（尤其 Windows 的 tesseract），逐个探一遍
_EXTRA_PATHS = {
    "tesseract": [
        r"C:\Program Files\Tesseract-OCR\tesseract.exe",
        r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
        os.path.expandvars(r"%LOCALAPPDATA%\Programs\Tesseract-OCR\tesseract.exe"),
        os.path.expandvars(r"%USERPROFILE%\scoop\apps\tesseract\current\tesseract.exe"),
        "/usr/local/bin/tesseract", "/opt/homebrew/bin/tesseract",
    ],
    "soffice": [
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    ],
}


def _cli(name):
    """先查 PATH，再查常见安装位置。返回可执行文件路径或 None。"""
    hit = shutil.which(name) or shutil.which(name + ".exe")
    if hit:
        return hit
    for p in _EXTRA_PATHS.get(name, []):
        if p and os.path.isfile(p):
            return p
    return None


DEPS = [
    ("PyMuPDF (fitz)",   lambda: _has("fitz"),        "pip install PyMuPDF"),
    ("python-docx",      lambda: _has("docx"),        "pip install python-docx"),
    ("Pillow",           lambda: _has("PIL"),         "pip install Pillow"),
    ("pdfplumber",       lambda: _has("pdfplumber"),  "pip install pdfplumber"),
    ("pytesseract",      lambda: _has("pytesseract"), "pip install pytesseract"),
    ("pdftotext",        lambda: bool(_cli("pdftotext")), "conda install -c conda-forge poppler"),
    ("pdfimages",        lambda: bool(_cli("pdfimages")), "conda install -c conda-forge poppler"),
    ("tesseract 引擎",    lambda: bool(_cli("tesseract")),
     "装 OCR 引擎：Windows 用 UB-Mannheim 安装包，勾选 Chinese(Simplified)+English"),
    ("LibreOffice",      lambda: bool(_cli("soffice") or _cli("soffice.exe")),
     "装 LibreOffice（只影响 .doc 老格式与 docx→pdf，不装也能读 pdf/docx）"),
]

# 必需项：没有就读不了主流文献
REQUIRED = {"PyMuPDF (fitz)", "python-docx"}


def tesseract_langs():
    """返回 tesseract 已装语言包列表。"""
    exe = _cli("tesseract")
    if not exe:
        return []
    try:
        out = subprocess.run([exe, "--list-langs"],
                             capture_output=True, text=True, errors="ignore")
        lines = (out.stdout or "").splitlines()
        return [l.strip() for l in lines[1:] if l.strip()]
    except Exception:
        return []


def _wire_pytesseract():
    """pytesseract 只认 PATH；若 tesseract 在非 PATH 位置，直接告诉它路径。"""
    try:
        import pytesseract
        exe = _cli("tesseract")
        if exe and not shutil.which("tesseract"):
            pytesseract.pytesseract.tesseract_cmd = exe
        return pytesseract
    except Exception:
        return None


def check_deps(verbose=True):
    caps, missing = {}, []
    for name, test, fix in DEPS:
        ok = False
        try:
            ok = bool(test())
        except Exception:
            ok = False
        caps[name] = ok
        if not ok:
            missing.append((name, fix))

    langs = tesseract_langs()
    caps["_tesseract_langs"] = langs

    if verbose:
        print("=" * 66)
        print("依赖自检")
        print("=" * 66)
        for name, _, _ in DEPS:
            print(f"  [{'OK ' if caps[name] else '缺 '}] {name}")
        if langs:
            print(f"         OCR 语言包：{', '.join(langs)}")
            if "chi_sim" not in langs:
                print("         ⚠️ 缺中文语言包 chi_sim —— 中文扫描件会把中文识别成乱码。")
                print("            修复：装 UB-Mannheim 安装包时勾选 Chinese(Simplified)，")
                print("            或把 chi_sim.traineddata 放进 tesseract 的 tessdata 目录。")
        if missing:
            print("\n缺失项与修复方式：")
            for name, fix in missing:
                flag = "（必需）" if name in REQUIRED else "（可选）"
                print(f"  - {name}{flag}: {fix}")
        hard = [n for n, _ in missing if n in REQUIRED]
        print("\n结论：" + ("核心依赖齐全。" if not hard else
                            f"缺少必需依赖 {hard}，抽取会失败。"))
        print("=" * 66)
    return caps


# ---------------------------------------------------------------- 小工具

def safe_name(s, maxlen=60):
    s = re.sub(r'[\\/:*?"<>|\r\n\t]+', "_", str(s)).strip(" .")
    s = re.sub(r"\s+", " ", s)
    return (s[:maxlen] or "未命名").strip()


def page_of_text(doc, text, start=1):
    """返回 text 首次出现的页码（1 起）。找不到返回 None。"""
    for i in range(start - 1, len(doc)):
        if doc[i].search_for(text):
            return i + 1
    return None


class Report:
    """记录抽取过程 → _抽取报告.md"""

    def __init__(self):
        self.lines, self.meta = [], {}
        self.n = {"text": 0, "tables": 0, "images": 0, "warn": 0, "ocr": 0}

    def h(self, t):
        self.lines.append(f"\n### {t}\n")

    def p(self, t):
        self.lines.append(f"- {t}")

    def warn(self, t):
        self.n["warn"] += 1
        self.lines.append(f"- ⚠️ {t}")

    def render(self, src):
        head = [
            "# 抽取报告", "",
            f"- 源文件：`{src}`",
            f"- 抽取时间：{datetime.now():%Y-%m-%d %H:%M:%S}",
            f"- 正文段落/行：{self.n['text']}",
            f"- 表格：{self.n['tables']}",
            f"- 内嵌图片：{self.n['images']}",
            f"- 警告：{self.n['warn']}",
            "",
            "> 本文件由 `scripts/lit_extract.py` 自动生成。",
            "> **抽不到 ≠ 原文没有**：拿不准的一律回原文核对，不要凭印象补。",
        ]
        if self.n["ocr"]:
            head += ["", f"> ⚠️ 本篇有 {self.n['ocr']} 页走了 OCR —— "
                         "OCR 有字符级错误，**所有数字必须回原文核对**。"]
        return "\n".join(head + self.lines) + "\n"


# ---------------------------------------------------------------- OCR

def ocr_pdf(path, rep, dpi=300):
    if not (_has("pytesseract") and _has("fitz") and _cli("tesseract")):
        return "", False
    try:
        import fitz
        from PIL import Image

        pytesseract = _wire_pytesseract()
        langs = tesseract_langs()
        lang = "chi_sim+eng" if "chi_sim" in langs else "eng"
        if "chi_sim" not in langs:
            rep.warn("无 chi_sim 语言包，OCR 用 eng —— 中文文献识别质量会明显下降。")

        parts = []
        with fitz.open(str(path)) as doc:
            for i, pg in enumerate(doc, 1):
                pix = pg.get_pixmap(dpi=dpi)
                img = Image.open(io.BytesIO(pix.tobytes("png")))
                parts.append(f"\n<!-- page {i} (OCR) -->\n")
                parts.append(pytesseract.image_to_string(img, lang=lang))
                rep.n["ocr"] += 1
        return "\n".join(parts), True
    except Exception as e:
        rep.warn(f"OCR 出错：{e}")
        return "", False


# ---------------------------------------------------------------- PDF

def extract_pdf(path, outdir, rep, ocr_mode):
    import fitz

    with fitz.open(str(path)) as doc:
        pages = [pg.get_text("text") for pg in doc]
        npage = max(len(doc), 1)

    chars = sum(len(t.strip()) for t in pages)
    per_page = chars / npage
    has_layer = per_page >= 80

    if not has_layer:
        rep.warn(f"文字层不可用（约 {per_page:.0f} 字符/页，共 {npage} 页），"
                 f"按 OCR 路径处理。")

    chunks, empty_pages = [], []
    for i, t in enumerate(pages, 1):
        if not t.strip():
            empty_pages.append(i)
        chunks.append(f"\n<!-- page {i} -->\n")
        chunks.append(t.rstrip())
    text = "\n".join(chunks)
    if empty_pages:
        rep.warn(f"以下页面文字层为空：{empty_pages}（多为整页图或扫描页）")

    need_ocr = (ocr_mode == "always") or (ocr_mode == "auto" and not has_layer)
    if need_ocr:
        ocr_text, ok = ocr_pdf(path, rep)
        if ok:
            text = (text + "\n" + ocr_text).strip()
            rep.p("已补充 OCR 文本（与文字层并存，注意去重）。")
        elif not _cli("tesseract"):
            rep.warn("需要 OCR 但没有 tesseract 引擎，正文可能残缺。")
        else:
            rep.warn("OCR 执行失败，正文可能残缺，请人工核对原文。")

    # ---- 内嵌位图：能直接抠原图就抠，质量最高 ----
    # 用**显示尺寸**而不是像素尺寸来筛：期刊 logo、CC 协议图标、二维码这类
    # 装饰在页面上占的位置很小，而真正的图会占一大块版面。
    imgdir = outdir / "images"
    imgdir.mkdir(parents=True, exist_ok=True)
    n, skipped = 0, 0
    with fitz.open(str(path)) as doc:
        for pno, pg in enumerate(doc, 1):
            for im in pg.get_images(full=True):
                xref = im[0]
                try:
                    rects = pg.get_image_rects(xref)
                except Exception:
                    rects = []
                if not rects:
                    continue                       # 无显示位置：蒙版，跳过
                w, h = im[2], im[3]
                r = rects[0]
                if r.width < 100 or r.height < 60:
                    skipped += 1                   # 页面上太小 → 装饰件
                    continue
                try:
                    blob = doc.extract_image(xref)
                except Exception as e:
                    rep.warn(f"第 {pno} 页 xref={xref} 抠取失败：{e}")
                    continue
                ext = "." + (blob.get("ext") or "png")
                dpi = round(w / max(r.width, 1) * 72)
                fn = imgdir / f"fig_p{pno:02d}_x{xref}{ext}"
                fn.write_bytes(blob["image"])
                n += 1
                rep.p(f"第 {pno} 页 位图 xref={xref} {w}×{h}px "
                      f"版面 {r.width:.0f}×{r.height:.0f}pt 约 {dpi}dpi "
                      f"→ `images/{fn.name}`")
    rep.n["images"] += n
    if skipped:
        rep.p(f"另跳过 {skipped} 个版面上过小的位图（logo / 图标 / 二维码一类）。")
    if n == 0:
        rep.p("未发现可用内嵌位图。原文的图若为矢量图（统计软件导出常见），"
              "请用 `crop` 按区域截取，见 SKILL.md「图表怎么拿到」。")

    return text


# ---------------------------------------------------------------- DOCX

def extract_docx(path, outdir, rep):
    try:
        import docx
        from docx.table import Table
        from docx.text.paragraph import Paragraph
        from docx.oxml.ns import qn
    except ImportError:
        rep.warn("未安装 python-docx，无法读 .docx。修复：pip install python-docx")
        return ""

    d = docx.Document(str(path))
    media = outdir / "images"
    media.mkdir(parents=True, exist_ok=True)

    md, tbl_i, img_i = [], 0, 0
    for child in d.element.body.iterchildren():
        if child.tag == qn("w:p"):
            para = Paragraph(child, d)
            t = para.text.strip()
            if t:
                rep.n["text"] += 1
                style = (para.style.name or "").lower() if para.style else ""
                m = re.search(r"(\d+)", style)
                if style.startswith("heading") or style.startswith("标题"):
                    md.append(f"\n{'#' * (min(int(m.group(1)), 6) if m else 1)} {t}\n")
                else:
                    md.append(t)
            for blip in child.findall(".//" + qn("a:blip")):
                rid = blip.get(qn("r:embed"))
                if not rid:
                    continue
                try:
                    part = d.part.related_parts[rid]
                    img_i += 1
                    ext = os.path.splitext(part.partname)[1] or ".png"
                    fn = media / f"fig{img_i:02d}{ext}"
                    fn.write_bytes(part.blob)
                    md.append(f"\n![图{img_i}](images/{fn.name})\n")
                except Exception as e:
                    rep.warn(f"内嵌图片 {rid} 抠取失败：{e}")

        elif child.tag == qn("w:tbl"):
            tbl_i += 1
            rep.n["tables"] += 1
            try:
                tb = Table(child, d)
                rows = [[re.sub(r"\s+", " ", c.text).strip() for c in r.cells]
                        for r in tb.rows]
                rows = [r for r in rows if any(r)]
                if not rows:
                    continue
                w = max(len(r) for r in rows)
                rows = [r + [""] * (w - len(r)) for r in rows]
                md.append(f"\n**表 {tbl_i}**\n")
                md.append("| " + " | ".join(rows[0]) + " |")
                md.append("|" + "---|" * w)
                for r in rows[1:]:
                    md.append("| " + " | ".join(r) + " |")
                md.append("")
            except Exception as e:
                rep.warn(f"表 {tbl_i} 解析失败：{e}")

    # word/media 直取（按内容去重，补漏掉的内嵌图）
    import hashlib
    seen = {hashlib.md5(f.read_bytes()).hexdigest()
            for f in media.glob("*") if f.is_file()}
    try:
        with zipfile.ZipFile(path) as z:
            for name in z.namelist():
                if not name.startswith("word/media/") or name.endswith("/"):
                    continue
                blob = z.read(name)
                hh = hashlib.md5(blob).hexdigest()
                if hh in seen:
                    continue
                ext = os.path.splitext(name)[1] or ".png"
                img_i += 1
                fn = media / f"fig{img_i:02d}{ext}"
                fn.write_bytes(blob)
                seen.add(hh)
    except Exception as e:
        rep.warn(f"word/media 直取失败：{e}")

    rep.n["images"] += img_i
    if tbl_i:
        rep.p(f"docx 表格 {tbl_i} 个已转成 Markdown 文本（取数据用）。"
              "报告里要贴**原样的表**：先 `soffice` 转 PDF 再用 crop 截取。")
    return "\n".join(md)


# ---------------------------------------------------------------- 图片输入

def extract_image(path, outdir, rep):
    media = outdir / "images"
    media.mkdir(parents=True, exist_ok=True)
    shutil.copy2(path, media / path.name)
    rep.n["images"] += 1
    if _has("pytesseract") and _cli("tesseract"):
        try:
            from PIL import Image
            pytesseract = _wire_pytesseract()
            langs = tesseract_langs()
            lang = "chi_sim+eng" if "chi_sim" in langs else "eng"
            txt = pytesseract.image_to_string(Image.open(str(path)), lang=lang)
            rep.n["ocr"] += 1
            rep.warn("输入是图片，正文来自 OCR —— 数字必须回原图核对。")
            return txt
        except Exception as e:
            rep.warn(f"OCR 失败：{e}")
    else:
        rep.warn("输入是图片但没装 tesseract，无法读出文字。")
    return ""


# ---------------------------------------------------------------- 元数据

DOI_RE = re.compile(r"\b10\.\d{4,9}/[-._;()/:A-Za-z0-9]+\b")


def guess_meta(text, rep):
    head = text[:6000]
    m = DOI_RE.search(head)
    if m:
        rep.meta["doi_guess"] = m.group(0).rstrip(".,;)")
    rep.meta["head_lines"] = [l.strip() for l in head.splitlines() if l.strip()][:15]
    rep.p("`_meta.json` 里的字段是**启发式猜测**，仅供打底；"
          "期刊分区、影响因子论文里不会有，必须另外查证后注明来源与年份。")


# ---------------------------------------------------------------- 主流程：extract

def cmd_extract(src, outroot, ocr_mode):
    src = Path(src)
    if not src.exists():
        raise SystemExit(f"找不到文件：{src}")
    outdir = Path(outroot) / safe_name(src.stem)
    outdir.mkdir(parents=True, exist_ok=True)

    rep, ext = Report(), src.suffix.lower()
    if ext == ".pdf":
        text = extract_pdf(src, outdir, rep, ocr_mode)
    elif ext == ".docx":
        text = extract_docx(src, outdir, rep)
    elif ext == ".doc":
        soff = _cli("soffice") or _cli("soffice.exe")
        if soff:
            rep.p("检测到 .doc 老格式，先用 LibreOffice 转 docx。")
            subprocess.run([soff, "--headless", "--convert-to", "docx",
                            "--outdir", str(outdir), str(src)],
                           capture_output=True, timeout=300)
            conv = list(outdir.glob("*.docx"))
            text = extract_docx(conv[0], outdir, rep) if conv else ""
            if not conv:
                rep.warn("LibreOffice 没转出 docx。")
        else:
            rep.warn("是 .doc 老格式且没装 LibreOffice，读不了。"
                     "修复：装 LibreOffice，或先用 Word 另存为 .docx。")
            text = ""
    elif ext in IMG_EXT:
        text = extract_image(src, outdir, rep)
    else:
        rep.warn(f"不支持的格式 `{ext}`。支持 .pdf / .docx / .doc / 图片。")
        text = ""

    rep.n["text"] = rep.n["text"] or text.count("\n")
    (outdir / "01_正文.md").write_text(text or "", encoding="utf-8")
    if not text.strip():
        rep.warn("正文为空！先解决抽取问题，**不得凭题目臆造内容**。")

    guess_meta(text, rep)
    (outdir / "_meta.json").write_text(
        json.dumps(rep.meta, ensure_ascii=False, indent=2), encoding="utf-8")
    (outdir / "_抽取报告.md").write_text(rep.render(str(src)), encoding="utf-8")

    print(f"\n完成 → {outdir}")
    print(f"  01_正文.md   {len(text):,} 字符")
    print(f"  images/      {rep.n['images']} 张")
    print(f"  表格         {rep.n['tables']} 个")
    print(f"  警告         {rep.n['warn']} 条（见 _抽取报告.md）")
    return outdir


# ---------------------------------------------------------------- figures

def cmd_figures(pdf):
    import fitz
    with fitz.open(str(pdf)) as d:
        print(f"共 {len(d)} 页。内嵌位图（版面上够大的才算内容图）：")
        print("-" * 78)
        print(f"{'页':>3} {'xref':>6} {'像素':>12} {'版面(pt)':>26} {'约dpi':>7}")
        print("-" * 78)
        found = 0
        for pno, pg in enumerate(d, 1):
            for im in pg.get_images(full=True):
                xref, w, h = im[0], im[2], im[3]
                try:
                    rects = pg.get_image_rects(xref)
                except Exception:
                    rects = []
                if not rects:
                    continue
                r = rects[0]
                if r.width < 100 or r.height < 60:
                    continue
                dpi = round(w / max(r.width, 1) * 72)
                print(f"{pno:>3} {xref:>6} {w:>6}×{h:<5} "
                      f"{r.width:>8.0f}×{r.height:<8.0f} {dpi:>7}")
                found += 1
        if not found:
            print("（无）→ 图多为矢量图，或表格是排版文字，用 crop 截区域。")
    return 0


# ---------------------------------------------------------------- locate

def cmd_locate(pdf, needle):
    import fitz
    with fitz.open(str(pdf)) as d:
        hits = 0
        for pno, pg in enumerate(d, 1):
            for r in pg.search_for(needle):
                print(f"第 {pno} 页  ({r.x0:.0f},{r.y0:.0f})-({r.x1:.0f},{r.y1:.0f})")
                hits += 1
        if not hits:
            print(f"没找到 {needle!r}。")
            print("提示：PDF 文字层可能把连字符/空格拆开或用了特殊字符，"
                  "换更短的关键词再试，或直接看 01_正文.md 确认原文写法。")
    return 0


# ---------------------------------------------------------------- crop

def _tight_x(page, y0, y1, fallback):
    """取 [y0,y1] 内所有文字块的横向并集，得到贴合内容的左右边界。"""
    xs0, xs1 = [], []
    try:
        for b in page.get_text("dict").get("blocks", []):
            bb = b.get("bbox")
            if not bb or bb[3] < y0 or bb[1] > y1:
                continue
            xs0.append(bb[0])
            xs1.append(bb[2])
    except Exception:
        pass
    return (min(xs0), max(xs1)) if xs0 else fallback


def cmd_crop(pdf, page, out, from_text, to_text, rect, dpi, pad, tight):
    import fitz
    src = Path(pdf)
    if not src.exists():
        print(f"找不到 PDF：{src}")
        return 1

    with fitz.open(str(src)) as doc:
        if page is None:
            if not from_text:
                print("请给页码，或用 --from-text 让脚本自动定位。")
                return 1
            page = page_of_text(doc, from_text)
            if page is None:
                print(f"全篇都找不到 {from_text!r}，无法定位。")
                return 1
            print(f"自动定位：{from_text!r} 在第 {page} 页。")
        if not (1 <= page <= len(doc)):
            print(f"页码 {page} 超出范围（共 {len(doc)} 页）")
            return 1

        pg = doc[page - 1]
        pr = pg.rect

        if rect:
            try:
                x0, y0, x1, y1 = [float(v) for v in rect.split(",")]
            except Exception:
                print("--rect 格式应为 x0,y0,x1,y1（单位 pt）")
                return 1
        else:
            h = pg.search_for(from_text)[:1] if from_text else []
            if not h:
                print(f"第 {page} 页找不到起始文字 {from_text!r}")
                print("用 `locate` 子命令确认它在哪一页、怎么写。")
                return 1
            y0 = h[0].y0 - pad
            if to_text:
                h2 = pg.search_for(to_text)[:1]
                if h2:
                    y1 = h2[0].y0 - pad
                else:
                    print(f"找不到结束文字 {to_text!r}，改为截到页底。")
                    y1 = pr.height - 20
            else:
                y1 = pr.height - 20
            if tight:
                xa, xb = _tight_x(pg, y0, y1, (36, pr.width - 36))
            else:
                xa, xb = 36, pr.width - 36
            x0, x1 = xa - pad, xb + pad

        clip = fitz.Rect(max(x0, 0), max(y0, 0), min(x1, pr.width), min(y1, pr.height))
        if clip.is_empty or clip.width < 5 or clip.height < 5:
            print(f"截取区域无效：{clip}")
            return 1

        out = Path(out)
        out.parent.mkdir(parents=True, exist_ok=True)
        pg.get_pixmap(clip=clip, dpi=dpi).save(str(out))

        inside = pg.get_text("text", clip=clip).strip()
        print(f"已截取 → {out}")
        print(f"  第 {page} 页｜区域 {clip}｜{dpi}dpi")
        print("  ---- 区域内的文字（核对截得对不对）----")
        rows = [l for l in inside.splitlines() if l.strip()]
        for l in rows[:14]:
            print("   ", l.strip()[:96])
        if len(rows) > 14:
            print(f"    ……（共 {len(rows)} 行）")
    return 0


# ---------------------------------------------------------------- main

def main():
    ap = argparse.ArgumentParser(
        description="心理学文献素材抽取器（正文 / 图表 / 元数据）")
    sub = ap.add_subparsers(dest="cmd")

    sub.add_parser("check", help="自检依赖")

    e = sub.add_parser("extract", help="抽取正文与内嵌图片")
    e.add_argument("source")
    e.add_argument("--out", default="_工作副本",
                   help="输出根目录，默认 ./_工作副本")
    e.add_argument("--ocr", default="auto", choices=["auto", "always", "never"])

    f = sub.add_parser("figures", help="列出 PDF 内嵌位图")
    f.add_argument("pdf")

    l = sub.add_parser("locate", help="查文字在第几页什么位置")
    l.add_argument("pdf")
    l.add_argument("needle")

    c = sub.add_parser("crop", help="截取图/表区域")
    c.add_argument("pdf")
    c.add_argument("page", nargs="?", type=int, default=None,
                   help="页码（从 1 起）；省略则由 --from-text 自动定位")
    c.add_argument("--out", required=True)
    c.add_argument("--from-text", help="起始文字（从它上方开始截）")
    c.add_argument("--to-text", help="结束文字（截到它上方为止）")
    c.add_argument("--rect", help="直接给坐标 x0,y0,x1,y1（pt）")
    c.add_argument("--dpi", type=int, default=300)
    c.add_argument("--pad", type=float, default=6.0, help="留白 pt")
    c.add_argument("--no-tight", action="store_true",
                   help="不自动收窄左右边界，按整页宽度截")

    args = ap.parse_args()

    if args.cmd is None or args.cmd == "check":
        caps = check_deps(verbose=True)
        return 0 if caps.get("PyMuPDF (fitz)") else 1

    if args.cmd == "extract":
        check_deps(verbose=False)
        cmd_extract(args.source, args.out, args.ocr)
        return 0

    if args.cmd == "figures":
        return cmd_figures(args.pdf)

    if args.cmd == "locate":
        return cmd_locate(args.pdf, args.needle)

    if args.cmd == "crop":
        return cmd_crop(args.pdf, args.page, args.out, args.from_text,
                        args.to_text, args.rect, args.dpi, args.pad,
                        not args.no_tight)

    ap.print_help()
    return 2


if __name__ == "__main__":
    sys.exit(main())
