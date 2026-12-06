# wechat-safe-pptx

**解决 AI / `python-pptx` 生成的 PPT 发手机微信预览出现白块遮挡、跨页串层、图片丢失与排版错位——同时完整保留可编辑 `.pptx` 原件。**

> **Fix mobile WeChat / iOS QuickLook (`OfficeImport`) rendering glitches for AI & `python-pptx` decks — zero AI tokens, 100% local, keeps `.pptx` fully editable.**

![Before vs After in iPhone WeChat](assets/before-after-wechat.svg)

---

## 为什么做这个项目？

用 **豆包 / Kimi / 飞书 / WPS AI / Claude / Cursor (`python-pptx`)** 做完一套 PPT，电脑上 PowerPoint / Keynote 看完全正常，结果发到手机微信一点开：

- 大面积**白色/深色方块覆盖文字与图片**，甚至上一页的卡片直接串层浮到下一页；
- 整份文件打开变成**纯白板**，或者转发卡片封面一片白；
- 电脑上排得刚好的标题和标签，在安卓/鸿蒙手机微信里**意外折行、挤出边框**。

很多人会说“转 PDF 不就行了？”——但在真实职场和答辩场景里，**领导和客户经常需要可编辑的 `.pptx` 原件二次修改**。

本项目提供 **“事后一键急救 + 源头 AI 预防”** 双重方案，全部纯本地、零 AI 算力、开源免费：

1. **自动化修复脚本 [`pptx_wechat_fixer.py`](./pptx_wechat_fixer.py)**：跨平台（macOS / Windows / Linux），1 秒自动清洗底层 OOXML 结构并复检零缺陷；附带 macOS 拖拽小工具构建脚本。
2. **通用 AI Agent Skill [`skills/wechat-safe-pptx/SKILL.md`](./skills/wechat-safe-pptx/SKILL.md)**：兼容 Claude Code / Cursor / Codex / Antigravity / 豆包 / Kimi / ChatGPT，装上后让 AI 从源头直接生成全端微信无错位的 `.pptx`。

---

## 一、快速上手：一键修复已翻车的 PPTX

### 1. 命令行运行（macOS / Windows / Linux 通用）

核心 XML 修复**仅依赖 Python 3 标准库**；安装可选依赖 `Pillow` 后，还会自动把 CMYK / 渐进式图片转码为移动端安全 sRGB，并在 macOS 上自动替换真实封面缩略图与导出高清 PDF。

```bash
git clone https://github.com/JasonWu0706/wechat-safe-pptx.git
cd wechat-safe-pptx

# 可选：安装 Pillow 开启图片标准化与 PDF 导出
pip install -r requirements.txt

# 1. 一键修复单个 PPT（默认在同目录生成「原文件名_微信兼容版.pptx」，不覆盖原稿且避开微信同名缓存）
python3 pptx_wechat_fixer.py 你的汇报.pptx

# 2. 修复 PPT 并同步导出高清 16:9 PDF
python3 pptx_wechat_fixer.py 你的汇报.pptx --pdf

# 3. 批量修复整个文件夹里的全部 PPTX
python3 pptx_wechat_fixer.py ./slides_folder

# 4. 仅体检诊断问题，不修改文件（支持 --json 给自动化流水线调用）
python3 pptx_wechat_fixer.py 你的汇报.pptx --audit-only

# 5. 如某次确需保留圆角矩形（仅清理阴影、字体声明、图片与底层结构）
python3 pptx_wechat_fixer.py 你的汇报.pptx --keep-roundrect
```

### 2. macOS 图形化拖拽小工具（免敲命令）

在 macOS 上运行一行脚本，即可在 `dist/` 目录生成原生拖拽应用 **`PPT微信修复器.app`**：

```bash
chmod +x scripts/build_macos_app.sh
./scripts/build_macos_app.sh
```

把生成的 `PPT微信修复器.app` 拖到桌面或程序坞（Dock），以后把任何 `.pptx` 文件或整个文件夹**直接拖到图标上松手**，弹窗选“仅修复 PPTX”或“修复并转高清 PDF”即可 1 秒搞定。

---

## 二、安装 AI Agent Skill（源头防翻车）

本仓库内置标准格式的 [`skills/wechat-safe-pptx/SKILL.md`](./skills/wechat-safe-pptx/SKILL.md)：

- **Claude Code / Cursor / Codex / Antigravity**：将 `skills/wechat-safe-pptx` 文件夹复制到你的全局或项目 skills 目录（例如 `~/.claude/skills/wechat-safe-pptx/` 或 `.agent/skills/wechat-safe-pptx/`）即可自动触发。
- **豆包 / Kimi / ChatGPT / 网页端 AI**：直接复制 [`SKILL.md`](./skills/wechat-safe-pptx/SKILL.md) 内容粘贴到自定义指令（Custom Instructions / 智能体系统提示词）或对话开头即可复刻同样效果。

---

## 三、底层原理：工具到底修了哪 6 类隐形 Bug？

通过对真实 iPhone 微信（Apple `OfficeImport` 内核）、安卓微信（X5 内核）、鸿蒙微信与 WPS 的多轮实机排查，发现 AI / `python-pptx` 生成的 PPT 在微信翻车主要源于以下底层 OOXML 缺陷，工具已全部实现确定性自动修复与零缺陷复检：

| 翻车症状 | 底层根因 | 本工具自动修复动作 |
| --- | --- | --- |
| **上一页白块/深色卡片串到下一页盖住文字** | Apple `OfficeImport` 解析 `roundRect` + `python-pptx` 默认注入的 `<p:style><a:effectRef idx="2">` 与 `theme1.xml` `<a:outerShdw>` 时存在跨页串层 Bug；且各页 `<p:cNvPr id>` 复用导致图层冲突 | 清空 `theme1.xml` 隐式阴影、移除形状 `<p:style>`、默认将高风险 `roundRect` 转为纯净 `rect`、全套重排跨页全局唯一 `cNvPr id` |
| **整份文件打不开 / 纯白板** | `python-pptx` 写入备注页后漏注册 `<p:notesMasterIdLst>`；宽屏残留 `type="screen4x3"`；`<p:grpSpPr/>` 缺少 `<a:xfrm>` | 自动补齐 `notesMasterIdLst`、修正精确 16:9 EMU 尺寸 `12192000 × 6858000`、同步 `docProps/app.xml` 真实页数、补全 `grpSpPr/xfrm` |
| **图片变白板 / 不显示** | CMYK / 渐进式 JPEG 在移动端轻内核解码失败；`<p:blipFill>` 缺少 `<a:srcRect/>` | Pillow 自动转码为标准基线非渐进 4:2:0 sRGB JPEG / 标准 PNG，并补齐 `<a:srcRect/>` |
| **安卓 / 鸿蒙微信文字错位、标签压字** | 默认 `<a:spAutoFit/>` 导致不同引擎重算框高；小标签上下内边距挤压；缺少 `<a:ea>`/`<a:cs>` 东亚字体声明 | 全部替换为 `<a:noAutofit/>`、归零小标签上下内边距并垂直居中、保留原字体同时补齐 `<a:ea>`/`<a:cs>` |
| **微信转发卡片封面一片白** | `python-pptx` 模板自带纯白占位 `docProps/thumbnail.jpeg` | macOS 下自动调用原生 QuickLook 渲染第 1 页真实缩略图替换 |

> **实测小贴士**：手机微信会对**同名旧文件**做强缓存。修复后默认生成 `原文件名_微信兼容版.pptx`，建议直接发这个新文件名给微信测试，避免看到旧缓存画面。

---

## 目录结构

```text
wechat-safe-pptx/
├── pptx_wechat_fixer.py            # 零 AI 跨平台核心修复与检测脚本
├── requirements.txt                # 可选依赖 (Pillow)
├── skills/
│   └── wechat-safe-pptx/
│       └── SKILL.md                # AI Agent 通用防翻车 Skill
├── scripts/
│   ├── droplet.applescript         # macOS 拖拽小工具源码
│   └── build_macos_app.sh          # 一键构建 PPT微信修复器.app
└── assets/
    └── before-after-wechat.svg     # 微信预览修复前后对比图
```

---

## License

[MIT License](./LICENSE) — 免费开源使用、修改与分发。如果它正好帮你避开了一次汇报社死，欢迎点个 Star ⭐ 分享给身边的同事和同学！
