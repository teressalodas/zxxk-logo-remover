# -*- coding: utf-8 -*-
#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""一键去除学科网/组卷网/学易金卷 docx/PDF 试卷中的 Logo 与水印。

单个脚本同时支持 Windows 和 macOS，运行时会自动识别当前系统。
需要 Python 3 和 Pillow；处理 PDF 还需要 PyMuPDF，缺少时会提示并支持自动安装。

用法：
    python 一键去Logo.py                 # 默认处理“下载”文件夹里的 docx 和 pdf
    python 一键去Logo.py 文件或文件夹...   # 处理指定文件/文件夹
    python 一键去Logo.py -r 文件夹        # 递归处理子文件夹
"""

import argparse
import io
import os
import posixpath
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

IS_WINDOWS = sys.platform.startswith("win")
IS_MACOS = sys.platform == "darwin"
OS_NAME = "Windows" if IS_WINDOWS else ("macOS" if IS_MACOS else sys.platform)
PIP_CMD = "python -m pip install pillow" if IS_WINDOWS else "python3 -m pip install pillow"
PIP_PDF_CMD = "python -m pip install pymupdf" if IS_WINDOWS else "python3 -m pip install pymupdf"

try:
    from PIL import Image
except Exception:  # Pillow 不可用时在 main() 中提示安装
    Image = None

try:
    import pymupdf
except Exception:  # 处理 PDF 时需要，缺失时在 main() 中提示安装
    pymupdf = None

# 学科网 Logo / 组卷网 Logo / “答疑巩固 学情分析”二维码 / 页脚 Logo 的 dHash 与宽高比
LOGO_TEMPLATES = [
    ("学科网Logo", 0x80A32B2BA9A9A59A, 100 / 40),
    ("组卷网Logo", 0x80A32929A5A5B5A0, 101 / 40),
    ("答疑巩固二维码", 0xDD94979D1C97D6DD, 400 / 150),
    ("学科网页脚Logo", 0x8284FEBABABCA6A0, 162 / 54),
    ("学易金卷Logo", 0x0100033333338050, 1951 / 60),
]
HASH_THRESHOLD = 8
ASPECT_TOLERANCE = 0.15
BRAND_RE = re.compile(r"学科网|组卷网|学易金卷|做好卷|zxxk\.com|zujuan\.xkw\.com", re.I)
IMAGE_EXTS = (".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".webp")
HF_PART_RE = re.compile(r"^word/(header|footer)\d*\.xml$")
HF_RELS_RE = re.compile(r"^word/_rels/(header|footer)\d*\.xml\.rels$")


def _to_gray_white_bg(im):
    """把带透明通道的图片铺到白底上再转灰度。"""
    if im.mode in ("RGBA", "LA") or (im.mode == "P" and "transparency" in im.info):
        rgba = im.convert("RGBA")
        bg = Image.new("RGBA", rgba.size, (255, 255, 255, 255))
        bg.alpha_composite(rgba)
        im = bg
    return im.convert("L")


def _dhash(im, size=8):
    resample = Image.Resampling.LANCZOS if hasattr(Image, "Resampling") else Image.LANCZOS
    g = _to_gray_white_bg(im).resize((size + 1, size), resample)
    px = g.tobytes()
    bits = 0
    for y in range(size):
        row = y * (size + 1)
        for x in range(size):
            bits = (bits << 1) | (1 if px[row + x] > px[row + x + 1] else 0)
    return bits


def _match_logo(im):
    if min(im.size) < 20:
        return None
    h = _dhash(im)
    aspect = im.width / im.height
    for name, ref_hash, ref_aspect in LOGO_TEMPLATES:
        if abs(aspect - ref_aspect) / ref_aspect > ASPECT_TOLERANCE:
            continue
        if bin(h ^ ref_hash).count("1") <= HASH_THRESHOLD:
            return name
    return None


def _is_blank_image(im):
    """判断是否是小尺寸纯色空白占位图。"""
    if max(im.size) > 100:
        return False
    rgb = im.convert("RGBA")
    bg = Image.new("RGBA", rgb.size, (255, 255, 255, 255))
    bg.alpha_composite(rgb)
    extrema = bg.convert("RGB").getextrema()
    return all(hi - lo <= 3 for lo, hi in extrema)


def _parse_rels(xml):
    rels = []
    for m in re.finditer(r"<Relationship\b[^>]*/>", xml):
        raw = m.group(0)
        rid = re.search(r'\bId="([^"]+)"', raw)
        typ = re.search(r'\bType="([^"]+)"', raw)
        tgt = re.search(r'\bTarget="([^"]+)"', raw)
        mode = re.search(r'\bTargetMode="([^"]+)"', raw)
        if rid and tgt:
            rels.append({
                "raw": raw,
                "id": rid.group(1),
                "type": typ.group(1) if typ else "",
                "target": tgt.group(1),
                "external": bool(mode and mode.group(1) == "External"),
            })
    return rels


def _rel_target_part(rels_name, target):
    if re.match(r"^[a-zA-Z]+://", target) or target.startswith("/"):
        return target.lstrip("/")
    if "/_rels/" in rels_name:
        base = rels_name.split("/_rels/")[0]
    else:
        base = ""
    return posixpath.normpath(posixpath.join(base, target))


def _remove_elements(xml, tags, rids):
    if not rids:
        return xml
    quoted = [f'"{r}"' for r in rids]

    def has_rid(s):
        return any(q in s for q in quoted)

    xml = re.sub(
        r"<mc:AlternateContent\b.*?</mc:AlternateContent>",
        lambda m: "" if has_rid(m.group(0)) else m.group(0),
        xml,
        flags=re.S,
    )
    for tag in tags:
        pat = re.compile(rf"<{tag}(?=[\s>])[^>]*>.*?</{tag}>", re.S)
        xml = pat.sub(lambda m: "" if has_rid(m.group(0)) else m.group(0), xml)
    return xml


def _remove_brand_runs(xml):
    pat = re.compile(r"<w:r(?=[\s>])[^>]*>.*?</w:r>", re.S)

    def repl(m):
        s = m.group(0)
        if "<w:t" not in s:
            return s
        text = "".join(re.findall(r"<w:t\b[^>]*>([^<]*)</w:t>", s))
        return "" if BRAND_RE.search(text) else s

    return pat.sub(repl, xml)


def _clean_rels(rels_xml, part_xml):
    """删除对应 XML 中已不再引用的图片关系。"""
    rels = _parse_rels(rels_xml)
    kept = []
    for rel in rels:
        used = re.search(r'r:\w+="%s"' % re.escape(rel["id"]), part_xml) is not None
        if rel["type"].endswith("/image") and not used:
            continue
        kept.append(rel)
    if len(kept) == len(rels):
        return rels_xml
    header = re.match(r".*?<Relationships\b[^>]*>", rels_xml, re.S)
    head = header.group(0) if header else '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    return head + "".join(r["raw"] for r in kept) + "</Relationships>"


def clean_docx(path, backup=True):
    path = Path(path)
    with zipfile.ZipFile(path) as z:
        infos = z.infolist()
        parts = {info.filename: z.read(info.filename) for info in infos}

    original_xml = {name: data for name, data in parts.items() if name.endswith(".xml") or name.endswith(".rels")}

    # 1. 读取各关系文件
    rels_by_part = {}
    for name, data in parts.items():
        if name.endswith(".rels"):
            try:
                rels_by_part[name] = _parse_rels(data.decode("utf-8"))
            except Exception:
                rels_by_part[name] = []

    # 2. 找出 Logo 图片：页眉/页脚里的图片一律视为 Logo；正文中按感知哈希匹配
    logo_parts = {}
    if Image is not None:
        for name, data in parts.items():
            if not name.startswith("word/media/"):
                continue
            if not name.lower().endswith(IMAGE_EXTS):
                continue
            try:
                im = Image.open(io.BytesIO(data))
                im.load()
            except Exception:
                continue
            label = _match_logo(im)
            if label:
                logo_parts[name] = label

    for rels_name, rels in rels_by_part.items():
        if not HF_RELS_RE.match(rels_name):
            continue
        for rel in rels:
            if rel["external"] or not rel["type"].endswith("/image"):
                continue
            part_name = _rel_target_part(rels_name, rel["target"])
            if part_name in parts and part_name.startswith("word/media/"):
                logo_parts.setdefault(part_name, "页眉/页脚Logo")

    # 3. 逐个 XML 部件清理
    modified_parts = set()
    removed_logo_labels = set()
    watermark_removed = False

    target_xml_parts = ["word/document.xml"] + [
        n for n in parts if HF_PART_RE.match(n)
    ]
    for part_name in target_xml_parts:
        if part_name not in parts:
            continue
        xml = parts[part_name].decode("utf-8")
        orig_xml = xml
        is_hf = bool(HF_PART_RE.match(part_name))
        rels_name = "word/_rels/" + part_name.split("/")[-1] + ".rels"
        rels = rels_by_part.get(rels_name, [])

        logo_rids = set()
        for rel in rels:
            if rel["external"] or not rel["type"].endswith("/image"):
                continue
            tgt_part = _rel_target_part(rels_name, rel["target"])
            if tgt_part in logo_parts:
                logo_rids.add(rel["id"])
                removed_logo_labels.add(logo_parts[tgt_part])

        extra_rids = set()
        if not is_hf and Image is not None:
            # 正文里的悬浮空白占位小图（学科网模板附带）也一并移除
            for m in re.finditer(r"<wp:anchor\b.*?</wp:anchor>", xml, re.S):
                block = m.group(0)
                emb = re.search(r'r:embed="([^"]+)"', block)
                if not emb:
                    continue
                for rel in rels:
                    if rel["id"] == emb.group(1) and not rel["external"]:
                        tgt_part = _rel_target_part(rels_name, rel["target"])
                        if tgt_part in parts and tgt_part.lower().endswith(IMAGE_EXTS):
                            try:
                                im = Image.open(io.BytesIO(parts[tgt_part]))
                                im.load()
                                if _is_blank_image(im):
                                    extra_rids.add(rel["id"])
                            except Exception:
                                pass
                        break

        xml = _remove_elements(xml, ["w:drawing", "w:pict", "w:object"], logo_rids | extra_rids)
        if extra_rids:
            modified_parts.add(part_name)

        if is_hf:
            # 页眉页脚中的 VML 水印（“学科网（北京）股份有限公司”“zxxk.com”等）全部移除
            xml = re.sub(r"<w:pict(?=[\s>])[^>]*>.*?</w:pict>", "", xml, flags=re.S)
            new_xml = _remove_brand_runs(xml)
            if new_xml != xml or "<w:pict" in orig_xml:
                watermark_removed = True
            xml = new_xml

        if xml != orig_xml:
            parts[part_name] = xml.encode("utf-8")
            modified_parts.add(part_name)

    # 4. 清理无用的图片关系与媒体文件
    for part_name in list(modified_parts):
        rels_name = "word/_rels/" + part_name.split("/")[-1] + ".rels"
        if rels_name in parts:
            old = parts[rels_name].decode("utf-8")
            new = _clean_rels(old, parts[part_name].decode("utf-8"))
            if new != old:
                parts[rels_name] = new.encode("utf-8")

    referenced = set()
    for name, data in parts.items():
        if not name.endswith(".rels"):
            continue
        try:
            rels = _parse_rels(data.decode("utf-8"))
        except Exception:
            continue
        for rel in rels:
            if rel["external"]:
                continue
            referenced.add(_rel_target_part(name, rel["target"]))

    for name in list(parts.keys()):
        if name.startswith("word/media/") and name not in referenced:
            del parts[name]

    # 5. 如果没有任何改动则跳过
    changed = any(
        parts.get(name) != data for name, data in original_xml.items()
    ) or any(info.filename not in parts for info in infos)
    if not changed:
        return {"status": "skip", "path": path}

    # 6. 校验 XML 合法性
    for part_name in modified_parts:
        ET.fromstring(parts[part_name])
    for part_name in modified_parts:
        rels_name = "word/_rels/" + part_name.split("/")[-1] + ".rels"
        if rels_name in parts:
            ET.fromstring(parts[rels_name])

    # 7. 备份并原子替换
    backup_path = None
    if backup:
        backup_dir = path.parent / "_学科网原始备份"
        backup_dir.mkdir(exist_ok=True)
        candidate = backup_dir / path.name
        if not candidate.exists():
            shutil.copy2(path, candidate)
            backup_path = candidate

    fd, tmp_name = tempfile.mkstemp(prefix=".zxxk_", suffix=".docx", dir=str(path.parent))
    os.close(fd)
    try:
        with zipfile.ZipFile(tmp_name, "w") as zout:
            for info in infos:
                if info.filename not in parts:
                    continue
                zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
                zi.compress_type = info.compress_type
                zi.external_attr = info.external_attr
                zi.internal_attr = info.internal_attr
                zi.create_system = info.create_system
                zout.writestr(zi, parts[info.filename])
        with zipfile.ZipFile(tmp_name) as zcheck:
            if zcheck.testzip() is not None:
                raise RuntimeError("生成的 docx 校验失败")
        os.replace(tmp_name, path)
    finally:
        if os.path.exists(tmp_name):
            os.remove(tmp_name)

    return {
        "status": "ok",
        "path": path,
        "logos": sorted(removed_logo_labels),
        "watermark": watermark_removed,
        "backup": backup_path,
    }


def _is_brand_text(text):
    text = (text or "").strip()
    if not text or len(text) > 30:
        return False
    return BRAND_RE.search(text) is not None


def clean_pdf(path, backup=True):
    """清理 PDF 中的 Logo 图片、二维码和品牌水印文字。"""
    path = Path(path)
    if pymupdf is None:
        raise RuntimeError("缺少 PyMuPDF，无法处理 PDF")
    doc = pymupdf.open(str(path))
    if doc.needs_pass:
        doc.close()
        raise RuntimeError("PDF 有密码保护，无法处理")

    removed_logo_labels = set()
    watermark_removed = False
    changed = False
    xref_cache = {}
    tmp_name = None
    try:
        for page in doc:
            image_changed = False
            text_changed = False
            smask_map = {im[0]: im[1] for im in page.get_images(full=True)}

            for info in page.get_image_info(xrefs=True):
                xref = info.get("xref", 0)
                if not xref:
                    continue
                if xref not in xref_cache:
                    label = None
                    try:
                        pix = pymupdf.Pixmap(doc, xref)
                        smask = smask_map.get(xref)
                        if smask:
                            mask = pymupdf.Pixmap(doc, smask)
                            pix = pymupdf.Pixmap(pix, mask)
                        label = _match_logo(pix.pil_image())
                    except Exception:
                        label = None
                    xref_cache[xref] = label
                label = xref_cache[xref]
                if label:
                    rect = pymupdf.Rect(info["bbox"])
                    if rect.width <= 0 or rect.height <= 0:
                        continue
                    page.add_redact_annot(rect, fill=(1, 1, 1))
                    removed_logo_labels.add(label)
                    image_changed = True

            if image_changed:
                # 第一阶段只移除 Logo 图片，不改动页面文字
                page.apply_redactions(
                    images=pymupdf.PDF_REDACT_IMAGE_REMOVE,
                    graphics=pymupdf.PDF_REDACT_LINE_ART_NONE,
                    text=pymupdf.PDF_REDACT_TEXT_NONE,
                )

            raw = page.get_text("rawdict")
            spans = []
            for block in raw.get("blocks", []):
                for line in block.get("lines", []):
                    for span in line.get("spans", []):
                        text = "".join(ch.get("c", "") for ch in span.get("chars", []))
                        span["_text"] = text
                        spans.append(span)
            content_rects = [
                pymupdf.Rect(s["bbox"]) for s in spans if not _is_brand_text(s["_text"])
            ]
            for span in spans:
                if not _is_brand_text(span["_text"]):
                    continue
                chars = span.get("chars", [])
                if not chars:
                    continue
                rect = pymupdf.Rect(span["bbox"])
                # 与正文重叠的浅色水印文字保留不动，避免误删试卷正文
                if any(rect.intersects(cr) for cr in content_rects):
                    continue
                page.add_redact_annot(rect, fill=False)
                watermark_removed = True
                text_changed = True

            if text_changed:
                # 第二阶段只移除水印文字，不影响任何图片
                page.apply_redactions(
                    images=pymupdf.PDF_REDACT_IMAGE_NONE,
                    graphics=pymupdf.PDF_REDACT_LINE_ART_NONE,
                    text=pymupdf.PDF_REDACT_TEXT_REMOVE,
                )

            if image_changed or text_changed:
                changed = True

        if not changed:
            return {"status": "skip", "path": path}

        backup_path = None
        if backup:
            backup_dir = path.parent / "_学科网原始备份"
            backup_dir.mkdir(exist_ok=True)
            candidate = backup_dir / path.name
            if not candidate.exists():
                shutil.copy2(path, candidate)
                backup_path = candidate

        fd, tmp_name = tempfile.mkstemp(prefix=".zxxk_", suffix=".pdf", dir=str(path.parent))
        os.close(fd)
        os.remove(tmp_name)
        doc.save(tmp_name, garbage=3, deflate=True)
        doc.close()
        with pymupdf.open(tmp_name) as check:
            if check.page_count < 1:
                raise RuntimeError("生成的 PDF 校验失败")
        os.replace(tmp_name, path)
    finally:
        try:
            doc.close()
        except Exception:
            pass
        if tmp_name and os.path.exists(tmp_name):
            os.remove(tmp_name)

    return {
        "status": "ok",
        "path": path,
        "logos": sorted(removed_logo_labels),
        "watermark": watermark_removed,
        "backup": backup_path,
    }


def collect_files(paths, recursive=False):
    files = []
    for raw in paths:
        p = Path(raw).expanduser()
        if p.is_file():
            if p.suffix.lower() in (".docx", ".pdf") and not p.name.startswith("~$"):
                files.append(p)
        elif p.is_dir():
            pattern = "**/*" if recursive else "*"
            for f in sorted(p.glob(pattern)):
                if f.is_file() and f.suffix.lower() in (".docx", ".pdf") and not f.name.startswith("~$"):
                    files.append(f)
        else:
            print(f"[警告] 找不到路径: {raw}")
    return files


def ensure_pillow(interactive):
    """缺少 Pillow 时给出对应系统的提示，交互模式下可自动安装。"""
    global Image
    if Image is not None:
        return True

    print("缺少图片处理库 Pillow，暂时无法运行。")
    if interactive:
        try:
            answer = input("是否现在自动安装 Pillow？[Y/n] ").strip().lower()
        except (EOFError, KeyboardInterrupt):
            answer = "n"
        if answer in ("", "y", "yes"):
            print("正在安装 Pillow，请稍候...")
            try:
                result = subprocess.run([sys.executable, "-m", "pip", "install", "pillow"])
                if result.returncode == 0:
                    from PIL import Image as _Image
                    Image = _Image
                    print("Pillow 安装成功，继续运行。\n")
                    return True
            except Exception:
                pass
            print("自动安装失败。")

    print("请先安装 Pillow，再重新运行本脚本：")
    print(f"    {PIP_CMD}")
    if IS_WINDOWS:
        print("（如果提示找不到 python，请先安装 Python 3：https://www.python.org/downloads/ ，安装时勾选 Add Python to PATH）")
    else:
        print("（如果提示找不到 python3，请先安装 Python 3：https://www.python.org/downloads/ ，或执行 brew install python）")
    return False


def ensure_pymupdf(interactive):
    """处理 PDF 前检查 PyMuPDF，交互模式下可自动安装。"""
    global pymupdf
    if pymupdf is not None:
        return True

    print("检测到 PDF 文件，处理 PDF 需要图片/文档库 PyMuPDF。")
    if interactive:
        try:
            answer = input("是否现在自动安装 PyMuPDF？[Y/n] ").strip().lower()
        except (EOFError, KeyboardInterrupt):
            answer = "n"
        if answer in ("", "y", "yes"):
            print("正在安装 PyMuPDF，请稍候...")
            try:
                result = subprocess.run([sys.executable, "-m", "pip", "install", "pymupdf"])
                if result.returncode == 0:
                    import pymupdf as _pymupdf
                    pymupdf = _pymupdf
                    print("PyMuPDF 安装成功，继续运行。\n")
                    return True
            except Exception:
                pass
            print("自动安装失败。")

    print("请先安装 PyMuPDF，再重新运行本脚本：")
    print(f"    {PIP_PDF_CMD}")
    print("（只处理 docx 的话不需要安装 PyMuPDF）")
    return False


def _pause(interactive, args):
    if interactive and not args.no_pause:
        try:
            input("\n按回车键退出...")
        except Exception:
            pass


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    parser = argparse.ArgumentParser(description="一键去除学科网/组卷网/学易金卷 docx/PDF 试卷中的 Logo 与水印")
    parser.add_argument("paths", nargs="*", help="要处理的 docx / pdf 文件或文件夹（留空则处理“下载”文件夹）")
    parser.add_argument("-r", "--recursive", action="store_true", help="递归处理子文件夹")
    parser.add_argument("--no-backup", action="store_true", help="不保留原始文件备份")
    parser.add_argument("--no-pause", action="store_true", help="处理结束后不等待按键")
    args = parser.parse_args()

    interactive = sys.stdin is not None and sys.stdin.isatty()
    print(f"检测到系统：{OS_NAME}")

    if not ensure_pillow(interactive):
        _pause(interactive, args)
        return 1

    paths = args.paths or [str(Path.home() / "Downloads")]
    files = collect_files(paths, args.recursive)
    if not files:
        print("没有找到需要处理的 .docx 或 .pdf 文件。")
        return 0

    if any(f.suffix.lower() == ".pdf" for f in files) and pymupdf is None:
        if not ensure_pymupdf(interactive):
            files = [f for f in files if f.suffix.lower() != ".pdf"]
            if not files:
                _pause(interactive, args)
                return 1
            print("已跳过 PDF 文件，只处理 docx。\n")

    print(f"共找到 {len(files)} 个文件，开始处理...\n")
    ok = skip = fail = 0
    for f in files:
        try:
            if f.suffix.lower() == ".pdf":
                res = clean_pdf(f, backup=not args.no_backup)
            else:
                res = clean_docx(f, backup=not args.no_backup)
        except Exception as e:
            fail += 1
            print(f"[失败] {f.name}\n       原因: {e}")
            continue
        if res["status"] == "skip":
            skip += 1
            print(f"[跳过] {f.name}（未发现学科网 Logo 或水印）")
        else:
            ok += 1
            details = []
            if res["logos"]:
                details.append("移除 " + "、".join(res["logos"]))
            if res["watermark"]:
                details.append("清理水印")
            print(f"[完成] {f.name}")
            print(f"       {('；'.join(details)) or '已清理 Logo'}")
            if res["backup"]:
                print(f"       原文件已备份到: {res['backup']}")
    print(f"\n处理结束：成功 {ok} 个，跳过 {skip} 个，失败 {fail} 个。")
    _pause(interactive, args)
    return 1 if fail else 0


if __name__ == "__main__":
    sys.exit(main())
