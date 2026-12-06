---
name: wechat-safe-pptx
description: >-
  Generate or repair editable .pptx presentations using python-pptx so they render
  with zero blank screens, zero missing/covered images, zero cross-slide shape bleed,
  and zero text drift across iPhone/Android/HarmonyOS WeChat preview, WPS, Keynote,
  and Microsoft PowerPoint.
---

# 全端（微信 / iOS / 安卓 / 鸿蒙 / PC）高兼容可编辑 PPTX 生成规范

当你需要生成、重构或修复 `.pptx` 演示文稿，且交付文件需要在**手机微信（iPhone / 安卓 / 鸿蒙）直接预览正常**、同时在 **PowerPoint / WPS / Keynote 中完全可编辑**时，必须严格遵守以下工作流与底层规范。

---

## 一、必须遵守的 6 条硬性铁律

### 1. 零高风险图形与零隐式阴影（防 iOS 微信跨页白块串层）
- **禁止**使用 `ROUNDED_RECTANGLE`（`roundRect`）、旋转后的预设图形、连接器（`cxnSp`）以及 `build_freeform`（`custGeom`）作为卡片或箭头。
- 全套卡片、色块、标签、分隔线一律使用**纯净无旋转直角矩形（`MSO_SHAPE.RECTANGLE` / `prst="rect"`）**。
- 方向箭头使用纯文本数学符号 **`→` / `↓` / `↑`**（不要用 `▶`，防止部分安卓机型劫持成蓝色 Emoji `▶️`）。
- 删除每个形状上的 `<p:style>`（彻底清除 `python-pptx` 默认注入的 `<a:effectRef idx="2">` 主题阴影），并清空 `ppt/theme/theme1.xml` 中 `<a:effectStyleLst>` 内的所有 `<a:outerShdw>` / `<a:scene3d>` / `<a:sp3d>`。

### 2. 锁死文本框与标签内边距（防跨端字体回退错位）
- 所有文本框与带文字形状必须显式设置 `tf.auto_size = MSO_AUTO_SIZE.NONE`（输出 `<a:noAutofit/>`，彻底清零 `<a:spAutoFit/>`）。
- 所有胶囊/直角标签必须清零上下内边距（`margin_top = margin_bottom = Inches(0)`、`line_spacing = 1.0`、`space_before = space_after = Pt(0)`、`vertical_anchor = MSO_ANCHOR.MIDDLE`），开启 `word_wrap = True`。
- **单行标题、数字指标与标签框宽度必须预留 ≥ 15% 安全余量**，防止安卓思源黑体 / 鸿蒙黑体略宽于苹果苹方而意外折行。

### 3. 全平台安全中文字体三件套声明
- 优先使用全端安全无衬线字体 `Microsoft YaHei`（Windows / WPS / 腾讯文档云端原生支持，macOS / iOS / 安卓 / 鸿蒙平滑映射到系统无衬线黑体），避免使用仅限单一系统的独占字体（如 `PingFang SC`）。
- 每个文字 `run` 必须同时显式写入 `<a:latin>`、`<a:ea>`、`<a:cs>` 三个字体标签。

### 4. 全端兼容图片封装（防图片白板 / 丢图）
- 插入任何图片前，必须经 Pillow 转码为**标准基线非渐进式 4:2:0 sRGB JPEG**（`progressive=False, subsampling="4:2:0"`，长边建议 ≤ 1400px），并使用简洁纯 ASCII 文件名。
- 每个 `<p:blipFill>` 必须在 `<a:blip>` 后紧接补齐 `<a:srcRect/>`。
- **图片下方禁止叠放同尺寸不透明底色卡片**（只允许无填充边框或并排拼接），防止移动端轻内核图层顺序解析异常把图片盖成白板。
- 若有真实封面渲染图，务必替换 `python-pptx` 模板自带的纯白空图 `docProps/thumbnail.jpeg`。

### 5. OOXML 底层结构与跨页全局唯一 ID 修复
- 初始化画布直接使用精确标准 16:9 EMU 尺寸：`12192000 × 6858000`（`13.3333" × 7.5"`），后处理删除 `ppt/presentation.xml` 中残留的 `type="screen4x3"`。
- 若 `ppt/_rels/presentation.xml.rels` 中存在 `notesMaster`（写入演讲者备注时会自动生成），必须在 `ppt/presentation.xml` 的 `<p:sldMasterIdLst>` 后紧接插入 `<p:notesMasterIdLst><p:notesMasterId r:id="对应rId"/></p:notesMasterIdLst>`。
- 同步更新 `docProps/app.xml` 中的 `<PresentationFormat>Widescreen</PresentationFormat>` 以及实际的 `<Slides>` / `<Notes>` 页数。
- 为每页 `<p:spTree><p:grpSpPr>` 补齐标准 `<a:xfrm>` 坐标节点。
- 为全套幻灯片的 `<p:cNvPr id="..." name="..."/>` 分配**跨页全局唯一 ID**（如 `页码 × 1000 + 序号`，保留根节点 `id="1"`），防止多页连续滚动预览发生 ID 复用串层。

### 6. 视觉设计克制与并列色阶原则
- 同级并列项（如 01–05、STEP 1–4、五重价值等）严格采用**统一配色与视觉权重**；仅对真正异质的模块（总结框、核心目标、合规底线、行动号召）才使用深色或强调差色。
- 不得保留任何平台水印或“由 AI 生成”字样（正文涉及的正常业务术语按用户要求保留）。

---

## 二、标准 Python 核心底座与自动零缺陷校验代码

生成 `.pptx` 时，必须复用以下基础组件，并在 `prs.save(out_path)` 之后立即调用 `harden_and_verify_pptx(out_path)`，只有控制台输出 `PASS ✅` 才允许交付：

```python
import os
import re
import shutil
import zipfile
import xml.etree.ElementTree as ET
from PIL import Image
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR, MSO_AUTO_SIZE
from pptx.oxml.ns import qn
from pptx.oxml import parse_xml

SAFE_FONT = "Microsoft YaHei"


def create_widescreen_prs():
    prs = Presentation()
    prs.slide_width = Emu(12192000)   # 标准 16:9
    prs.slide_height = Emu(6858000)
    return prs


def _apply_cjk_font(run, size_pt, bold, rgb, font_name=SAFE_FONT):
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.color.rgb = rgb
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:ea", "a:cs"):
        for old in rPr.findall(qn(tag)):
            rPr.remove(old)
        rPr.append(parse_xml(
            f'<{tag} xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" typeface="{font_name}"/>'
        ))


def add_safe_rect(slide, x, y, w, h, fill_rgb=None, line_rgb=None, line_pt=1.0):
    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill_rgb is None:
        sh.fill.background()
    else:
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill_rgb
    if line_rgb is None:
        sh.line.fill.background()
    else:
        sh.line.color.rgb = line_rgb
        sh.line.width = Pt(line_pt)
    sh.shadow.inherit = False
    st = sh._element.find(qn("p:style"))
    if st is not None:
        sh._element.remove(st)
    return sh


def add_safe_textbox(slide, x, y, w, h, text, size=13, bold=False, rgb=RGBColor(0x1B, 0x28, 0x24),
                     align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.TOP, ls=1.30):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = valign
    tf.margin_left = tf.margin_right = Inches(0.02)
    tf.margin_top = tf.margin_bottom = Inches(0.01)
    for i, ln in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = ls
        p.space_before = p.space_after = Pt(0)
        r = p.add_run()
        r.text = ln
        _apply_cjk_font(r, size, bold, rgb)
    return tb


def add_safe_badge(slide, x, y, w, h, text, bg_rgb, fg_rgb=RGBColor(0xFF, 0xFF, 0xFF), size=10.5, bold=True):
    sh = add_safe_rect(slide, x, y, w, h, fill_rgb=bg_rgb)
    tf = sh.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = Inches(0.02)
    tf.margin_top = tf.margin_bottom = Inches(0.0)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    p.line_spacing = 1.0
    p.space_before = p.space_after = Pt(0)
    r = p.add_run()
    r.text = text
    _apply_cjk_font(r, size, bold, fg_rgb)
    return sh


def add_safe_picture(slide, img_path, tmp_ascii_path, x, y, w, h, max_edge=1400):
    im = Image.open(img_path).convert("RGB")
    iw, ih = im.size
    tar = w / h
    if iw / ih > tar:
        nw = int(ih * tar)
        im = im.crop(((iw - nw) // 2, 0, (iw + nw) // 2, ih))
    else:
        nh = int(iw / tar)
        im = im.crop((0, (ih - nh) // 2, iw, (ih + nh) // 2))
    if max(im.size) > max_edge:
        im.thumbnail((max_edge, max_edge), Image.Resampling.LANCZOS)
    im.save(tmp_ascii_path, format="JPEG", quality=90, progressive=False, optimize=True, subsampling="4:2:0")
    pic = slide.shapes.add_picture(tmp_ascii_path, Inches(x), Inches(y), width=Inches(w), height=Inches(h))
    bf = pic._element.find(qn("p:blipFill"))
    if bf is not None and bf.find(qn("a:srcRect")) is None:
        blip = bf.find(qn("a:blip"))
        if blip is not None:
            bf.insert(list(bf).index(blip) + 1, parse_xml(
                '<a:srcRect xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/>'
            ))
    return pic


def harden_and_verify_pptx(pptx_path, thumb_jpg_path=None):
    NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
    NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
    NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("p", NS_P)
    ET.register_namespace("a", NS_A)
    ET.register_namespace("r", NS_R)

    tmp = pptx_path + ".hardened.tmp"
    with zipfile.ZipFile(pptx_path, "r") as zin:
        rels_root = ET.fromstring(zin.read("ppt/_rels/presentation.xml.rels"))
        notes_master_rid = next(
            (r.attrib["Id"] for r in rels_root if r.attrib.get("Type", "").endswith("/notesMaster")),
            None,
        )
        slide_count = sum(1 for r in rels_root if r.attrib.get("Type", "").endswith("/slide"))
        notes_count = sum(1 for n in zin.namelist() if re.match(r"ppt/notesSlides/notesSlide\d+\.xml$", n))

        with zipfile.ZipFile(tmp, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == "ppt/presentation.xml":
                    root = ET.fromstring(data)
                    if notes_master_rid and root.find(f"{{{NS_P}}}notesMasterIdLst") is None:
                        nm_lst = ET.Element(f"{{{NS_P}}}notesMasterIdLst")
                        nm_id = ET.SubElement(nm_lst, f"{{{NS_P}}}notesMasterId")
                        nm_id.set(f"{{{NS_R}}}id", notes_master_rid)
                        idx = next((i + 1 for i, c in enumerate(root) if c.tag == f"{{{NS_P}}}sldMasterIdLst"), 0)
                        root.insert(idx, nm_lst)
                    sldSz = root.find(f"{{{NS_P}}}sldSz")
                    if sldSz is not None:
                        sldSz.set("cx", "12192000")
                        sldSz.set("cy", "6858000")
                        sldSz.attrib.pop("type", None)
                    data = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + ET.tostring(root, encoding="unicode")).encode("utf-8")

                elif item.filename == "docProps/app.xml":
                    s = data.decode("utf-8")
                    s = s.replace("<PresentationFormat>On-screen Show (4:3)</PresentationFormat>", "<PresentationFormat>Widescreen</PresentationFormat>")
                    s = re.sub(r"<Slides>\d+</Slides>", f"<Slides>{slide_count}</Slides>", s)
                    s = re.sub(r"<Notes>\d+</Notes>", f"<Notes>{notes_count}</Notes>", s)
                    data = s.encode("utf-8")

                elif item.filename == "ppt/theme/theme1.xml":
                    s = data.decode("utf-8")
                    s = re.sub(
                        r"<a:effectStyleLst>.*?</a:effectStyleLst>",
                        "<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>",
                        s, flags=re.DOTALL,
                    )
                    data = s.encode("utf-8")

                elif item.filename == "docProps/thumbnail.jpeg" and thumb_jpg_path and os.path.exists(thumb_jpg_path):
                    with open(thumb_jpg_path, "rb") as tf:
                        data = tf.read()

                elif re.match(r"ppt/slides/slide(\d+)\.xml$", item.filename):
                    s_num = int(re.match(r"ppt/slides/slide(\d+)\.xml$", item.filename).group(1))
                    root = ET.fromstring(data)
                    seq = 1
                    for cnv in root.findall(f".//{{{NS_P}}}cNvPr"):
                        if cnv.attrib.get("id") == "1" and cnv.attrib.get("name", "") == "":
                            continue
                        cnv.set("id", str(s_num * 1000 + seq))
                        cnv.set("name", f"S{s_num:02d}_El_{seq}")
                        seq += 1
                    body = ET.tostring(root, encoding="unicode")
                    body = re.sub(
                        r"<p:grpSpPr\s*/>",
                        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>',
                        body,
                    )
                    body = re.sub(r'(<a:latin typeface="([^"]+)"\s*/>)(?!<a:ea)', r'\1<a:ea typeface="\2"/>', body)
                    data = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + body).encode("utf-8")

                zout.writestr(item.filename, data)

    shutil.move(tmp, pptx_path)

    # 跨平台纯 Python 零缺陷断言（Windows / Linux / macOS / 云端沙箱通用）
    with zipfile.ZipFile(pptx_path, "r") as z:
        assert z.testzip() is None, "ZIP 压缩包损坏"
        pres = z.read("ppt/presentation.xml").decode("utf-8")
        assert "screen4x3" not in pres, "残留 4:3 类型声明"
        if notes_master_rid:
            assert "notesMasterIdLst" in pres, "缺少 notesMasterIdLst 注册"
        assert "outerShdw" not in z.read("ppt/theme/theme1.xml").decode("utf-8"), "theme1.xml 仍含阴影"
        all_ids = []
        ns = {"p": NS_P, "a": NS_A}
        for n in z.namelist():
            if re.match(r"ppt/slides/slide\d+\.xml$", n):
                s = z.read(n).decode("utf-8")
                assert "spAutoFit" not in s, f"{n} 含 spAutoFit"
                assert "roundRect" not in s, f"{n} 含 roundRect"
                assert "custGeom" not in s, f"{n} 含 custGeom"
                assert "effectRef" not in s, f"{n} 含 effectRef 隐式阴影"
                assert "<p:grpSpPr><a:xfrm>" in s, f"{n} 缺少 grpSpPr/xfrm"
                r = ET.fromstring(s)
                for cnv in r.findall(".//p:cNvPr", ns):
                    if cnv.attrib.get("id") != "1":
                        all_ids.append(cnv.attrib.get("id"))
        assert len(all_ids) == len(set(all_ids)), "存在跨页重复 cNvPr ID"
    print(f"PASS ✅ {pptx_path} | slides={slide_count}, unique_ids={len(all_ids)}, 0 defects")
```

---

## 三、交付前视觉核查（按运行环境自动适配）
1. **必过项（全平台通用）**：运行上述 `harden_and_verify_pptx()` 并确认输出 `PASS ✅`。
2. **可选视觉渲染核查**：
   - **Linux / 云端沙箱（如 ChatGPT 代码解释器）**：若环境装有 LibreOffice，执行 `soffice --headless --convert-to pdf out.pptx && pdftoppm -png -r 120 out.pdf page` 检查渲染效果，并顺手交付同版高清 PDF。
   - **macOS 本地环境**：执行 `qlmanage -t -s 1600 -o /tmp out.pptx` 检查原生 Office 渲染缩略图。
3. **微信防缓存提示**：每次修改后重新发微信测试，建议更换新文件名（如加 `_v2`），防止手机微信读取旧同名缓存。
