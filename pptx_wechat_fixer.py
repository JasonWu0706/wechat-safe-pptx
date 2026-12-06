#!/usr/bin/env python3
"""
PPTX 微信全端兼容自动修复与检测工具 (Zero-AI, Cross-Platform)
------------------------------------------------------------
自动检测并修复 python-pptx / 各类工具生成的 .pptx 在手机微信（iPhone / 安卓 / 鸿蒙）
预览时出现的：整份白板、图片不显示、上一页卡片串页遮挡、文本框错位、标签压字等问题。

用法:
  python3 pptx_wechat_fixer.py <文件或文件夹>... [选项]

选项:
  --pdf               同步导出高清 16:9 PDF（macOS 用原生 QuickLook，Linux/Win 用 LibreOffice）
  --keep-roundrect    保留圆角矩形（默认关闭，即自动转为纯直角矩形以彻底规避 iOS 微信串层 Bug）
  --overwrite         直接覆盖原文件（默认生成「原文件名_微信兼容版.pptx」以避开微信同名缓存）
  --audit-only        仅体检检测，不修改也不生成文件
  --json              以 JSON 格式输出检测/修复结果（方便程序集成）
"""

import argparse
import io
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
import xml.etree.ElementTree as ET

try:
    from PIL import Image
    HAS_PIL = True
except ImportError:
    HAS_PIL = False

NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"

ET.register_namespace("p", NS_P)
ET.register_namespace("a", NS_A)
ET.register_namespace("r", NS_R)
ET.register_namespace("p14", NS_P14)


def _xml_bytes(root):
    body = ET.tostring(root, encoding="unicode")
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + body).encode("utf-8")


def _is_white_image(raw_bytes):
    if not HAS_PIL:
        return False
    try:
        im = Image.open(io.BytesIO(raw_bytes)).convert("RGB")
        extrema = im.getextrema()
        return all(lo >= 250 and hi >= 250 for lo, hi in extrema)
    except Exception:
        return False


def _normalize_media_image(filename, raw_bytes):
    """Normalize JPEG/PNG into mobile-safe sRGB baseline JPEG or clean RGBA PNG."""
    if not HAS_PIL:
        return raw_bytes, False
    ext = os.path.splitext(filename)[1].lower()
    if ext not in (".jpg", ".jpeg", ".png"):
        return raw_bytes, False
    try:
        im = Image.open(io.BytesIO(raw_bytes))
        fmt = (im.format or "").upper()
        needs_fix = False

        if ext in (".jpg", ".jpeg"):
            is_prog = bool(im.info.get("progressive") or im.info.get("progression"))
            if fmt != "JPEG" or im.mode != "RGB" or is_prog or max(im.size) > 2000:
                needs_fix = True
            if needs_fix:
                im = im.convert("RGB")
                if max(im.size) > 2000:
                    im.thumbnail((2000, 2000), Image.Resampling.LANCZOS)
                buf = io.BytesIO()
                im.save(buf, format="JPEG", quality=90, progressive=False, optimize=True, subsampling="4:2:0")
                return buf.getvalue(), True
        elif ext == ".png":
            if im.mode not in ("RGB", "RGBA") or fmt != "PNG":
                needs_fix = True
            if needs_fix:
                im = im.convert("RGBA" if "A" in im.getbands() else "RGB")
                buf = io.BytesIO()
                im.save(buf, format="PNG", optimize=True)
                return buf.getvalue(), True
    except Exception:
        return raw_bytes, False
    return raw_bytes, False


def _render_slide_qlmanage(pptx_path, out_dir, size_px=2000):
    """Render first slide via macOS QuickLook (qlmanage -t). Returns PNG path or None."""
    if sys.platform != "darwin" or not shutil.which("qlmanage"):
        return None
    try:
        subprocess.run(
            ["qlmanage", "-t", "-s", str(size_px), "-o", out_dir, pptx_path],
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            timeout=35,
            check=False,
        )
        png_path = os.path.join(out_dir, os.path.basename(pptx_path) + ".png")
        if os.path.exists(png_path) and os.path.getsize(png_path) > 1000:
            return png_path
    except Exception:
        pass
    return None


def _generate_real_thumbnail(pptx_path):
    """Try generating a real 640x360 cover thumbnail JPEG using macOS QuickLook."""
    if not HAS_PIL or sys.platform != "darwin" or not shutil.which("qlmanage"):
        return None
    with tempfile.TemporaryDirectory(prefix="pptx_thumb_") as td:
        png = _render_slide_qlmanage(pptx_path, td, size_px=1000)
        if not png:
            return None
        try:
            im = Image.open(png).convert("RGB")
            im.thumbnail((640, 360), Image.Resampling.LANCZOS)
            buf = io.BytesIO()
            im.save(buf, format="JPEG", quality=88, progressive=False, subsampling="4:2:0")
            return buf.getvalue()
        except Exception:
            return None


def export_pdf(pptx_path, pdf_path):
    """Export PPTX to crisp PDF using LibreOffice (if available) or macOS QuickLook."""
    # 1. Prefer LibreOffice if installed (vector PDF, cross-platform)
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if soffice:
        out_dir = os.path.dirname(os.path.abspath(pdf_path))
        try:
            subprocess.run(
                [soffice, "--headless", "--convert-to", "pdf", "--outdir", out_dir, pptx_path],
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                timeout=120,
                check=True,
            )
            generated = os.path.join(out_dir, os.path.splitext(os.path.basename(pptx_path))[0] + ".pdf")
            if os.path.exists(generated):
                if os.path.abspath(generated) != os.path.abspath(pdf_path):
                    shutil.move(generated, pdf_path)
                return True, "LibreOffice 矢量导出"
        except Exception:
            pass

    # 2. macOS native QuickLook slide-by-slide HD PDF export (exact Apple OfficeImport rendering)
    if sys.platform == "darwin" and shutil.which("qlmanage") and HAS_PIL:
        with tempfile.TemporaryDirectory(prefix="pptx_pdf_") as td:
            with zipfile.ZipFile(pptx_path, "r") as zin:
                pres_root = ET.fromstring(zin.read("ppt/presentation.xml"))
                sldIdLst = pres_root.find(f"{{{NS_P}}}sldIdLst")
                n_slides = len(list(sldIdLst)) if sldIdLst is not None else 0
                if n_slides == 0:
                    return False, "未找到幻灯片页面"

                # Determine slide aspect ratio
                sldSz = pres_root.find(f"{{{NS_P}}}sldSz")
                cx = int(sldSz.attrib.get("cx", "12192000")) if sldSz is not None else 12192000
                cy = int(sldSz.attrib.get("cy", "6858000")) if sldSz is not None else 6858000

                probes = []
                for idx in range(n_slides):
                    probe_p = os.path.join(td, f"s{idx+1:03d}.pptx")
                    with zipfile.ZipFile(probe_p, "w", zipfile.ZIP_DEFLATED) as zout:
                        for item in zin.infolist():
                            data = zin.read(item.filename)
                            if item.filename == "ppt/presentation.xml":
                                r = ET.fromstring(data)
                                lst = r.find(f"{{{NS_P}}}sldIdLst")
                                chosen = list(lst)[idx]
                                lst.remove(chosen)
                                lst.insert(0, chosen)
                                data = _xml_bytes(r)
                            zout.writestr(item.filename, data)
                    probes.append(probe_p)

            # Batch-invoke qlmanage in chunks of 12 for speed
            for i in range(0, len(probes), 12):
                chunk = probes[i:i+12]
                subprocess.run(
                    ["qlmanage", "-t", "-s", "2000", "-o", td] + chunk,
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL,
                    timeout=90,
                    check=False,
                )

            pages = []
            target_w = 1920
            target_h = max(600, int(round(target_w * (cy / cx))))
            for probe_p in probes:
                png = probe_p + ".png"
                if os.path.exists(png):
                    im = Image.open(png).convert("RGB").resize((target_w, target_h), Image.Resampling.LANCZOS)
                    pages.append(im)

            if len(pages) == n_slides:
                pages[0].save(
                    pdf_path,
                    "PDF",
                    resolution=144.0,
                    save_all=True,
                    append_images=pages[1:],
                    quality=92,
                )
                return True, f"macOS QuickLook 原生引擎导出（{n_slides} 页高清）"
            return False, f"QuickLook 仅渲染了 {len(pages)}/{n_slides} 页"

    return False, "当前系统未检测到 LibreOffice 或 macOS QuickLook（请安装 LibreOffice 或在 Mac 上运行）"


def audit_pptx(pptx_path):
    """Audit a PPTX file without modifying it and return structured diagnostics."""
    report = {
        "file": pptx_path,
        "zip_ok": False,
        "slides": 0,
        "notes": 0,
        "issues": {
            "missing_notes_master_reg": False,
            "screen4x3_conflict": False,
            "app_xml_mismatch": False,
            "white_thumbnail": False,
            "theme_shadows": 0,
            "shape_style_shadows": 0,
            "roundRect_count": 0,
            "spAutoFit_count": 0,
            "missing_ea_font": 0,
            "missing_srcRect": 0,
            "missing_grp_xfrm": 0,
            "duplicate_shape_ids": 0,
            "non_standard_images": 0,
        },
        "warnings": {
            "custGeom_slides": [],
            "rotated_shapes_slides": [],
            "emoji_triangle_slides": [],
        },
    }

    with zipfile.ZipFile(pptx_path, "r") as z:
        report["zip_ok"] = (z.testzip() is None)
        names = set(z.namelist())

        rels_root = ET.fromstring(z.read("ppt/_rels/presentation.xml.rels"))
        has_notes_master_rel = any(r.attrib.get("Type", "").endswith("/notesMaster") for r in rels_root)
        slide_count = sum(1 for r in rels_root if r.attrib.get("Type", "").endswith("/slide"))
        notes_count = sum(1 for n in names if re.match(r"ppt/notesSlides/notesSlide\d+\.xml$", n))
        report["slides"] = slide_count
        report["notes"] = notes_count

        pres_xml = z.read("ppt/presentation.xml").decode("utf-8")
        pres_root = ET.fromstring(pres_xml)
        if has_notes_master_rel and pres_root.find(f"{{{NS_P}}}notesMasterIdLst") is None:
            report["issues"]["missing_notes_master_reg"] = True
        sldSz = pres_root.find(f"{{{NS_P}}}sldSz")
        if sldSz is not None:
            cx = int(sldSz.attrib.get("cx", "0"))
            cy = int(sldSz.attrib.get("cy", "1"))
            if sldSz.attrib.get("type") == "screen4x3" and cx / max(cy, 1) > 1.5:
                report["issues"]["screen4x3_conflict"] = True

        if "docProps/app.xml" in names:
            app_xml = z.read("docProps/app.xml").decode("utf-8")
            m_s = re.search(r"<Slides>(\d+)</Slides>", app_xml)
            if (m_s and int(m_s.group(1)) != slide_count) or ("On-screen Show (4:3)" in app_xml and sldSz is not None and int(sldSz.attrib.get("cx", "0")) > 10000000):
                report["issues"]["app_xml_mismatch"] = True

        if "docProps/thumbnail.jpeg" in names and _is_white_image(z.read("docProps/thumbnail.jpeg")):
            report["issues"]["white_thumbnail"] = True

        if "ppt/theme/theme1.xml" in names:
            th = z.read("ppt/theme/theme1.xml").decode("utf-8")
            report["issues"]["theme_shadows"] = th.count("outerShdw") + th.count("scene3d") + th.count("sp3d")

        # Check media images
        if HAS_PIL:
            for n in names:
                if n.startswith("ppt/media/") and os.path.splitext(n)[1].lower() in (".jpg", ".jpeg", ".png"):
                    raw = z.read(n)
                    try:
                        im = Image.open(io.BytesIO(raw))
                        ext = os.path.splitext(n)[1].lower()
                        if ext in (".jpg", ".jpeg") and (im.mode != "RGB" or im.info.get("progressive") or im.info.get("progression") or (im.format or "").upper() != "JPEG"):
                            report["issues"]["non_standard_images"] += 1
                    except Exception:
                        report["issues"]["non_standard_images"] += 1

        all_ids = []
        slide_files = sorted(
            [n for n in names if re.match(r"ppt/slides/slide\d+\.xml$", n)],
            key=lambda x: int(re.search(r"slide(\d+)\.xml$", x).group(1)),
        )
        for sf in slide_files:
            s_num = int(re.search(r"slide(\d+)\.xml$", sf).group(1))
            s_txt = z.read(sf).decode("utf-8")
            root = ET.fromstring(s_txt)

            report["issues"]["shape_style_shadows"] += s_txt.count("effectRef")
            report["issues"]["roundRect_count"] += s_txt.count('prst="roundRect"')
            report["issues"]["spAutoFit_count"] += s_txt.count("spAutoFit")
            report["issues"]["missing_ea_font"] += len(re.findall(r'<a:latin typeface="[^"]+"\s*/>(?!<a:ea)', s_txt))
            if re.search(r"<p:grpSpPr\s*/>", s_txt):
                report["issues"]["missing_grp_xfrm"] += 1

            for bf in root.findall(f".//{{{NS_P}}}blipFill"):
                if bf.find(f"{{{NS_A}}}blip") is not None and bf.find(f"{{{NS_A}}}srcRect") is None:
                    report["issues"]["missing_srcRect"] += 1

            for cnv in root.findall(f".//{{{NS_P}}}cNvPr"):
                cid = cnv.attrib.get("id")
                if cid and not (cid == "1" and cnv.attrib.get("name", "") == ""):
                    all_ids.append(cid)

            if "custGeom" in s_txt:
                report["warnings"]["custGeom_slides"].append(s_num)
            if 'rot="' in s_txt:
                report["warnings"]["rotated_shapes_slides"].append(s_num)
            if "▶" in s_txt or "◀" in s_txt:
                report["warnings"]["emoji_triangle_slides"].append(s_num)

        report["issues"]["duplicate_shape_ids"] = len(all_ids) - len(set(all_ids))

    return report


def fix_pptx(input_path, output_path=None, keep_roundrect=False, make_pdf=False):
    """Fully repair a PPTX for WeChat (iOS/Android/HarmonyOS) + WPS + PowerPoint."""
    input_path = os.path.abspath(input_path)
    if not output_path:
        base, ext = os.path.splitext(input_path)
        output_path = f"{base}_微信兼容版{ext}"
    output_path = os.path.abspath(output_path)

    before = audit_pptx(input_path)
    stats = {
        "notes_master_fixed": False,
        "sldSz_fixed": False,
        "app_xml_fixed": False,
        "theme_shadows_cleared": 0,
        "shape_styles_removed": 0,
        "roundRect_converted": 0,
        "spAutoFit_locked": 0,
        "ea_fonts_added": 0,
        "small_badge_margins_fixed": 0,
        "srcRect_added": 0,
        "grp_xfrm_added": 0,
        "unique_ids_assigned": 0,
        "images_normalized": 0,
        "thumbnail_replaced": False,
    }

    tmp_path = output_path + ".fixing.tmp"
    os.makedirs(os.path.dirname(output_path), exist_ok=True)

    with zipfile.ZipFile(input_path, "r") as zin:
        rels_root = ET.fromstring(zin.read("ppt/_rels/presentation.xml.rels"))
        notes_master_rid = next(
            (r.attrib["Id"] for r in rels_root if r.attrib.get("Type", "").endswith("/notesMaster")),
            None,
        )
        slide_count = sum(1 for r in rels_root if r.attrib.get("Type", "").endswith("/slide"))
        notes_count = sum(1 for n in zin.namelist() if re.match(r"ppt/notesSlides/notesSlide\d+\.xml$", n))
        is_widescreen = False

        # Peek slide dimensions
        pres_peek = ET.fromstring(zin.read("ppt/presentation.xml"))
        sz_peek = pres_peek.find(f"{{{NS_P}}}sldSz")
        if sz_peek is not None:
            cx0 = int(sz_peek.attrib.get("cx", "0"))
            cy0 = int(sz_peek.attrib.get("cy", "1"))
            if cx0 / max(cy0, 1) > 1.5:
                is_widescreen = True

        with zipfile.ZipFile(tmp_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)

                # 1. Fix ppt/presentation.xml
                if item.filename == "ppt/presentation.xml":
                    root = ET.fromstring(data)
                    if notes_master_rid and root.find(f"{{{NS_P}}}notesMasterIdLst") is None:
                        nm_lst = ET.Element(f"{{{NS_P}}}notesMasterIdLst")
                        nm_id = ET.SubElement(nm_lst, f"{{{NS_P}}}notesMasterId")
                        nm_id.set(f"{{{NS_R}}}id", notes_master_rid)
                        idx = next((i + 1 for i, c in enumerate(root) if c.tag == f"{{{NS_P}}}sldMasterIdLst"), 0)
                        root.insert(idx, nm_lst)
                        stats["notes_master_fixed"] = True

                    sldSz = root.find(f"{{{NS_P}}}sldSz")
                    if sldSz is not None and is_widescreen:
                        if sldSz.attrib.get("type") == "screen4x3":
                            del sldSz.attrib["type"]
                            stats["sldSz_fixed"] = True
                        # Snap near-16:9 (e.g. 12191695 from Inches(13.333)) to exact 12192000
                        if abs(int(sldSz.attrib.get("cx", "0")) - 12192000) < 2000:
                            sldSz.set("cx", "12192000")
                            stats["sldSz_fixed"] = True
                    data = _xml_bytes(root)

                # 2. Fix docProps/app.xml
                elif item.filename == "docProps/app.xml":
                    s = data.decode("utf-8")
                    orig_s = s
                    if is_widescreen:
                        s = s.replace("<PresentationFormat>On-screen Show (4:3)</PresentationFormat>", "<PresentationFormat>Widescreen</PresentationFormat>")
                    s = re.sub(r"<Slides>\d+</Slides>", f"<Slides>{slide_count}</Slides>", s)
                    s = re.sub(r"<Notes>\d+</Notes>", f"<Notes>{notes_count}</Notes>", s)
                    if s != orig_s:
                        stats["app_xml_fixed"] = True
                    data = s.encode("utf-8")

                # 3. Clear theme1.xml implicit drop shadows / 3D effects
                elif item.filename == "ppt/theme/theme1.xml":
                    s = data.decode("utf-8")
                    sh_cnt = s.count("outerShdw") + s.count("scene3d") + s.count("sp3d")
                    if sh_cnt > 0:
                        s = re.sub(
                            r"<a:effectStyleLst>.*?</a:effectStyleLst>",
                            "<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>",
                            s,
                            flags=re.DOTALL,
                        )
                        stats["theme_shadows_cleared"] = sh_cnt
                    data = s.encode("utf-8")

                # 4. Normalize embedded media images (baseline non-progressive sRGB JPEG / clean PNG)
                elif item.filename.startswith("ppt/media/"):
                    new_data, changed = _normalize_media_image(item.filename, data)
                    if changed:
                        stats["images_normalized"] += 1
                    data = new_data

                # 5. Fix every slide XML
                elif re.match(r"ppt/slides/slide(\d+)\.xml$", item.filename):
                    s_num = int(re.match(r"ppt/slides/slide(\d+)\.xml$", item.filename).group(1))
                    root = ET.fromstring(data)

                    # 5a. Ensure spTree/grpSpPr has standard <a:xfrm>
                    spTree = root.find(f".//{{{NS_P}}}spTree")
                    if spTree is not None:
                        grpSpPr = spTree.find(f"{{{NS_P}}}grpSpPr")
                        if grpSpPr is not None and grpSpPr.find(f"{{{NS_A}}}xfrm") is None:
                            xfrm = ET.SubElement(grpSpPr, f"{{{NS_A}}}xfrm")
                            ET.SubElement(xfrm, f"{{{NS_A}}}off", {"x": "0", "y": "0"})
                            ET.SubElement(xfrm, f"{{{NS_A}}}ext", {"cx": "0", "cy": "0"})
                            ET.SubElement(xfrm, f"{{{NS_A}}}chOff", {"x": "0", "y": "0"})
                            ET.SubElement(xfrm, f"{{{NS_A}}}chExt", {"cx": "0", "cy": "0"})
                            stats["grp_xfrm_added"] += 1

                    # 5b. Assign globally unique cNvPr/@id and @name across slides
                    seq = 1
                    for cnv in root.findall(f".//{{{NS_P}}}cNvPr"):
                        if cnv.attrib.get("id") == "1" and cnv.attrib.get("name", "") == "":
                            continue
                        cnv.set("id", str(s_num * 1000 + seq))
                        cnv.set("name", f"S{s_num:02d}_El_{seq}")
                        seq += 1
                        stats["unique_ids_assigned"] += 1

                    # 5c. Fix shapes: remove <p:style> (implicit shadow), optional roundRect->rect,
                    #     lock autofit (<a:noAutofit/>), zero margins on small badges, complete <a:ea>/<a:cs>
                    for sp in root.findall(f".//{{{NS_P}}}sp"):
                        # Strip <p:style> (theme effectRef idx="2" shadow trigger in iOS WeChat)
                        st = sp.find(f"{{{NS_P}}}style")
                        if st is not None:
                            sp.remove(st)
                            stats["shape_styles_removed"] += 1

                        spPr = sp.find(f"{{{NS_P}}}spPr")
                        shape_cy = 0
                        if spPr is not None:
                            ext_el = spPr.find(f".//{{{NS_A}}}ext")
                            if ext_el is not None:
                                shape_cy = int(ext_el.attrib.get("cy", "0"))
                            prstGeom = spPr.find(f"{{{NS_A}}}prstGeom")
                            if prstGeom is not None and not keep_roundrect and prstGeom.attrib.get("prst") == "roundRect":
                                prstGeom.set("prst", "rect")
                                avLst = prstGeom.find(f"{{{NS_A}}}avLst")
                                if avLst is not None:
                                    for ch in list(avLst):
                                        avLst.remove(ch)
                                stats["roundRect_converted"] += 1

                        txBody = sp.find(f"{{{NS_P}}}txBody")
                        if txBody is not None:
                            bodyPr = txBody.find(f"{{{NS_A}}}bodyPr")
                            if bodyPr is not None:
                                # Replace <a:spAutoFit/> with <a:noAutofit/>
                                spAuto = bodyPr.find(f"{{{NS_A}}}spAutoFit")
                                if spAuto is not None:
                                    idx_af = list(bodyPr).index(spAuto)
                                    bodyPr.remove(spAuto)
                                    bodyPr.insert(idx_af, ET.Element(f"{{{NS_A}}}noAutofit"))
                                    stats["spAutoFit_locked"] += 1

                                # For small badge/pill shapes (height <= 0.65" = 594360 EMU) with actual text
                                has_text = any((t.text or "").strip() for t in txBody.findall(f".//{{{NS_A}}}t"))
                                is_txbox = sp.find(f".//{{{NS_P}}}cNvSpPr")
                                is_shape_badge = (is_txbox is None or is_txbox.attrib.get("txBox") != "1")
                                if has_text and is_shape_badge and 0 < shape_cy <= 594360:
                                    bodyPr.set("tIns", "0")
                                    bodyPr.set("bIns", "0")
                                    bodyPr.set("lIns", "18288")
                                    bodyPr.set("rIns", "18288")
                                    bodyPr.set("anchor", "ctr")
                                    bodyPr.set("wrap", "square")
                                    if bodyPr.find(f"{{{NS_A}}}noAutofit") is None:
                                        bodyPr.append(ET.Element(f"{{{NS_A}}}noAutofit"))
                                    stats["small_badge_margins_fixed"] += 1

                            # Complete <a:ea> & <a:cs> matching whatever font <a:latin> uses (NO font override!)
                            for rPr in txBody.findall(f".//{{{NS_A}}}rPr"):
                                latin = rPr.find(f"{{{NS_A}}}latin")
                                if latin is not None:
                                    tf_name = latin.attrib.get("typeface")
                                    if tf_name and not tf_name.startswith("+"):
                                        if rPr.find(f"{{{NS_A}}}ea") is None:
                                            ea = ET.Element(f"{{{NS_A}}}ea", {"typeface": tf_name})
                                            rPr.insert(list(rPr).index(latin) + 1, ea)
                                            stats["ea_fonts_added"] += 1
                                        if rPr.find(f"{{{NS_A}}}cs") is None:
                                            ea_el = rPr.find(f"{{{NS_A}}}ea")
                                            pos = list(rPr).index(ea_el) + 1 if ea_el is not None else list(rPr).index(latin) + 1
                                            rPr.insert(pos, ET.Element(f"{{{NS_A}}}cs", {"typeface": tf_name}))

                    # 5d. Ensure every <p:blipFill> has <a:srcRect/> after <a:blip>
                    for bf in root.findall(f".//{{{NS_P}}}blipFill"):
                        blip = bf.find(f"{{{NS_A}}}blip")
                        if blip is not None and bf.find(f"{{{NS_A}}}srcRect") is None:
                            bf.insert(list(bf).index(blip) + 1, ET.Element(f"{{{NS_A}}}srcRect"))
                            stats["srcRect_added"] += 1

                    data = _xml_bytes(root)

                zout.writestr(item.filename, data)

    shutil.move(tmp_path, output_path)

    # 6. Replace blank white docProps/thumbnail.jpeg with real Slide 1 cover thumbnail (macOS QuickLook)
    if before["issues"]["white_thumbnail"]:
        real_thumb = _generate_real_thumbnail(output_path)
        if real_thumb:
            tmp2 = output_path + ".thumb.tmp"
            with zipfile.ZipFile(output_path, "r") as zin, zipfile.ZipFile(tmp2, "w", zipfile.ZIP_DEFLATED) as zout:
                for item in zin.infolist():
                    if item.filename == "docProps/thumbnail.jpeg":
                        zout.writestr(item.filename, real_thumb)
                    else:
                        zout.writestr(item.filename, zin.read(item.filename))
            shutil.move(tmp2, output_path)
            stats["thumbnail_replaced"] = True

    # 7. Re-audit repaired output to confirm zero defects
    after = audit_pptx(output_path)
    critical_left = (
        int(not after["zip_ok"])
        + int(after["issues"]["missing_notes_master_reg"])
        + int(after["issues"]["screen4x3_conflict"])
        + after["issues"]["theme_shadows"]
        + after["issues"]["shape_style_shadows"]
        + after["issues"]["spAutoFit_count"]
        + after["issues"]["missing_srcRect"]
        + after["issues"]["missing_grp_xfrm"]
        + after["issues"]["duplicate_shape_ids"]
        + (0 if keep_roundrect else after["issues"]["roundRect_count"])
    )

    pdf_result = None
    if make_pdf:
        pdf_out = os.path.splitext(output_path)[0] + ".pdf"
        ok, msg = export_pdf(output_path, pdf_out)
        pdf_result = {"ok": ok, "path": pdf_out if ok else None, "note": msg}

    return {
        "input": input_path,
        "output": output_path,
        "passed": critical_left == 0,
        "stats": stats,
        "before_issues": before["issues"],
        "after_issues": after["issues"],
        "warnings": after["warnings"],
        "pdf": pdf_result,
    }


def collect_pptx_paths(inputs):
    paths = []
    for inp in inputs:
        if os.path.isdir(inp):
            for root_dir, _, files in os.walk(inp):
                for f in sorted(files):
                    if f.lower().endswith(".pptx") and not f.startswith("~$") and "_微信兼容版" not in f:
                        paths.append(os.path.join(root_dir, f))
        elif os.path.isfile(inp) and inp.lower().endswith(".pptx"):
            paths.append(inp)
    return paths


def format_human_report(res):
    st = res["stats"]
    lines = [
        f"{'✅ 修复通过 (PASS)' if res['passed'] else '⚠️ 存在残留项'}: {os.path.basename(res['output'])}",
        f"  输出位置: {res['output']}",
        f"  修复明细: 阴影清理 {st['shape_styles_removed'] + st['theme_shadows_cleared']} 处 | "
        f"圆角转直角 {st['roundRect_converted']} 处 | "
        f"文本框锁死 {st['spAutoFit_locked']} 处 | "
        f"字体补全 {st['ea_fonts_added']} 处 | "
        f"图片优化 {st['images_normalized']} 张 | "
        f"全局唯一ID {st['unique_ids_assigned']} 个",
    ]
    extras = []
    if st["notes_master_fixed"]:
        extras.append("补齐 notesMasterIdLst")
    if st["sldSz_fixed"]:
        extras.append("修正 16:9 sldSz")
    if st["app_xml_fixed"]:
        extras.append("同步 app.xml 页数")
    if st["srcRect_added"]:
        extras.append(f"补齐 srcRect ×{st['srcRect_added']}")
    if st["grp_xfrm_added"]:
        extras.append(f"补齐 grpSpPr/xfrm ×{st['grp_xfrm_added']}")
    if st["thumbnail_replaced"]:
        extras.append("替换真实封面缩略图")
    if extras:
        lines.append("  结构修复: " + "、".join(extras))
    w = res["warnings"]
    if w["custGeom_slides"]:
        lines.append(f"  💡 提示: 第 {w['custGeom_slides']} 页含自定义矢量图形（已原样保留，未破坏手绘内容）")
    if w["emoji_triangle_slides"]:
        lines.append(f"  💡 提示: 第 {w['emoji_triangle_slides']} 页含 ▶/◀ 符号，部分安卓机可能转为蓝色 Emoji，建议改用 →/←")
    if res["pdf"]:
        if res["pdf"]["ok"]:
            lines.append(f"  📄 已同步导出 PDF: {res['pdf']['path']} ({res['pdf']['note']})")
        else:
            lines.append(f"  ⚠️ PDF 导出失败: {res['pdf']['note']}")
    return "\n".join(lines)


def main():
    parser = argparse.ArgumentParser(description="PPTX 微信全端兼容自动修复与检测工具（零 AI 算力）")
    parser.add_argument("inputs", nargs="+", help="一个或多个 .pptx 文件或目录")
    parser.add_argument("--pdf", action="store_true", help="同步导出高清 PDF")
    parser.add_argument("--keep-roundrect", action="store_true", help="保留圆角矩形（默认自动转直角以防 iOS 微信串层）")
    parser.add_argument("--overwrite", action="store_true", help="直接覆盖原文件")
    parser.add_argument("--audit-only", action="store_true", help="仅检测不修改")
    parser.add_argument("--json", action="store_true", help="输出 JSON 格式结果")
    args = parser.parse_args()

    targets = collect_pptx_paths(args.inputs)
    if not targets:
        print("未找到任何 .pptx 文件。", file=sys.stderr)
        sys.exit(1)

    results = []
    for p in targets:
        if args.audit_only:
            results.append(audit_pptx(p))
        else:
            out_p = p if args.overwrite else None
            results.append(fix_pptx(p, output_path=out_p, keep_roundrect=args.keep_roundrect, make_pdf=args.pdf))

    if args.json:
        print(json.dumps(results, ensure_ascii=False, indent=2))
    else:
        for r in results:
            if args.audit_only:
                print(json.dumps(r, ensure_ascii=False, indent=2))
            else:
                print(format_human_report(r))
                print()


if __name__ == "__main__":
    main()
