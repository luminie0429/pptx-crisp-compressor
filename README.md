# pptx-crisp-compressor · PPTX 极清自适应压缩工具

> 把动辄 200+ MB 的重度图文 PPT 一键压进 `<20 MB` / `<10 MB` 评审红线，同时保持 `3000×1688`（约 300 DPI）锐利字迹。支持 Windows 拖拽即用，零成本替代收费 PPT 压缩服务。
>
> *Adaptive high-resolution PPTX compressor: renders slides at 3000px width and binary-searches the maximum JPEG quality (prioritizing 4:4:4 chroma for crisp colored text) to stay strictly below any MB upload limit.*

---

## 为什么做这个工具？

竞赛网评、项目申报、投递材料常要求 PPT 严格 `<20 MB` 或 `<10 MB`，但带高清图、嵌入字体和 GIF 的原稿动辄 200–400 MB：

- **直接用 PPT 自带「另存为图片演示文稿」**：默认仅按 `96 DPI`（`1600×900`）导出，却开了 `Q=90` 的高画质保存——体积预算全耗在低像素上，文字一放大就发虚，遇到单页漏网 PNG 还会白白吃掉好几 MB。
- **核心解法（高分辨率 + 自适应最优画质）**：人眼对文字边缘的**像素密度**极其敏感，对高清图缩小播放后被平滑掉的轻度 JPEG 压缩噪点几乎无感。本工具把每页渲染到 **`3000×1688`（3.5 倍像素）**，再用多线程二分查找在目标体积预算内拉满最高 JPEG 质量（预算宽裕时自动启用 `4:4:4` 无色度抽样，保护深色背景上的金色/红色文字不晕边）。

### 真实压测对比（254.65 MB / 43 页重度图文含动图 PPT）

| 方案 | 输出体积 | 单页分辨率 | JPEG 画质 | 文字清晰度与体验 |
| :--- | :--- | :--- | :--- | :--- |
| 原稿（含 4 个 GIF + 5 个嵌入字体） | 254.65 MB | 混杂 | — | 无法通过 `<20 MB` 上传校验 |
| PowerPoint 默认「另存为图片」 | 17.76 MB | `1600 × 900`（96 DPI） | Q=90（含单张 4.18 MB PNG） | 小字明显发虚 |
| 市面付费压缩参考 | 19.96 MB | `3000 × 1688`（300 DPI） | Q=50（4:2:0） | 较清晰，但动图拍平易出现首帧黑屏且需付费 |
| **本工具 v1.0** | **18.29 MB** | **`3000 × 1688`（300 DPI）** | **Q=64（4:2:0 + 霍夫曼优化）** | **边缘更干净锐利，自动预警动图页，零成本本地运行** |

---

## 核心特性

- **三种输入自动识别**：
  - `.pptx` / `.ppt`：自动通过只读副本调用本地 Microsoft PowerPoint（兼容回退 WPS）导出高保真矢量 PDF 后再高清渲染，100% 保留特殊字体与排版，绝不干扰正在编辑的原文件。
  - `.pdf`：直接跳过 Office 导出，**约 25 秒**极速完成高清渲染与封装（适合无 Office 环境或需反复微调体积上限时使用）。
  - **图片文件夹**：按自然页码顺序（`1, 2, ..., 10`）读取整页导出的 PNG/JPG/WEBP 等图片，统一压制并封装成 PPTX。
- **精准卡死体积红线**：保守按十进制 MB（`1,000,000 B`）计算上限，确保在十进制与二进制（MiB）平台均严格达标；若页数极多或目标极紧，自动按 `3000 → 2560 → 2160 → 1920 → 1600 → 1280` 阶梯平滑降档，绝不压爆。
- **动图/视频排雷提醒**：压缩 `.pptx` 前自动只读扫描所有页面，提前打印包含 GIF/视频的页码，避免动态演示页（如打字机效果）静帧后停留在空白第 1 帧。
- **永不覆盖原稿**：默认在原文件同目录输出 `<原文件名>_极清压缩_<目标>MB.pptx`。

---

## 快速上手

### 1. 环境准备

需要 Python 3.9+：

```bash
pip install -r requirements.txt
```

> 若输入 `.pptx` / `.ppt`，需本机已安装 Microsoft PowerPoint 或 WPS（Windows）；若仅输入 `.pdf` 或图片文件夹，跨平台免装 Office 即可直接运行。

### 2. Windows 零门槛拖拽用法（推荐）

直接把任意 `.pptx`、`.pdf` 或整页图片文件夹拖到 `一键拖拽压缩PPT_v1.bat` 图标上：

1. 按提示输入目标上限 MB（**直接按回车默认 `19.5`**，严守 `<20 MB` 红线）；
2. 等待终端跑完，新文件自动生成在原文件同目录。

> **极速技巧**：如果一份 200+ MB 的 PPT 需要反复试不同大小，先在 PPT 里手动「另存为 PDF」，再把 PDF 拖到 `.bat` 上，跳过 Office 导 PDF 的耗时，~25 秒即可出片。

### 3. 命令行进阶用法

```bash
# 默认压到 <= 19.5 MB（3000px 宽，自动色度策略）
python ppt_compressor_v1.py presentation.pptx

# 自定义目标上限（如严卡 10 MB 以内）
python ppt_compressor_v1.py presentation.pptx -t 9.5

# 直接从 PDF 极速压缩，并强制开启 4:4:4 护彩字模式（适合页数少、预算充裕的精简版）
python ppt_compressor_v1.py slides.pdf -t 19.5 -m 444

# 保留原 PPTX 的演讲者备注，并自定义输出路径
python ppt_compressor_v1.py presentation.pptx --keep-notes -o output_19MB.pptx
```

| 参数 | 默认值 | 说明 |
| :--- | :--- | :--- |
| `-t, --target` | `19.5` | 目标体积上限（十进制 MB） |
| `-w, --width` | `3000` | 最高渲染宽度像素（16:9 对应 `3000×1688`） |
| `-m, --mode` | `auto` | 色度抽样：`auto`（优先 `4:4:4`，紧预算切 `4:2:0`）/ `444` / `420` |
| `--keep-notes` | 关闭 | 保留原 `.pptx` 的演讲者备注 |
| `-o, --output` | 自动生成 | 自定义输出 `.pptx` 路径（禁止覆盖原文件） |

---

## 项目文件

```text
pptx-crisp-compressor/
├── ppt_compressor_v1.py        # 核心压缩与封装脚本
├── 一键拖拽压缩PPT_v1.bat       # Windows 拖拽即用启动器
├── requirements.txt            # Python 依赖清单
├── ppt_compressor_迭代日志.md   # 版本迭代记录与实测复盘
├── LICENSE                     # MIT License
└── .gitignore                  # 默认屏蔽所有 .pptx/.pdf/图片，防误传隐私文件
```

## License

MIT © 2026 luminie
