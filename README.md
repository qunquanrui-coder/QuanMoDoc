<div align="center">
  <img src="docs/assets/logo.png" alt="泉墨工坊 QuanMoDoc Logo" width="112" height="112" />

  <h1>泉墨工坊 · QuanMoDoc</h1>
  <p><strong>面向 Windows 办公场景的本地桌面文档处理工坊</strong>（原名「泉泉的百宝箱」）</p>

  <p>
    <img src="https://img.shields.io/badge/Version-v2.8.0-0ea5e9?style=flat-square" alt="Version v2.8.0" />
    <img src="https://img.shields.io/badge/Platform-Windows%2010%2F11%20x64-14b8a6?style=flat-square" alt="Windows 10/11 x64" />
    <img src="https://img.shields.io/badge/Python-3.10%2B-3b82f6?style=flat-square" alt="Python 3.10+" />
    <img src="https://img.shields.io/badge/OCR-PP--OCRv5%2Fv6%20多进程%20%2B%20Tesseract-10b981?style=flat-square" alt="PP-OCRv5/v6 Multiprocess + Tesseract" />
    <img src="https://img.shields.io/badge/Tests-163%20Passed-22c55e?style=flat-square" alt="163 Tests Passed" />
    <img src="https://img.shields.io/badge/Privacy-100%25%20本地离线-6366f1?style=flat-square" alt="100% Offline" />
  </p>

  <p>
    集成 <strong>标书防废标体检（含金额大小写与参数一致性核验）、评标索引定位校准、Word 批量换皮替换、保红章去灰底漂白、证照 A4 拼版、PDF 骑缝章与书签管理、交付级 Word 排版、PDF 外链修复、多进程 AI OCR 与自动化流水线</strong> 共 <strong>24 项工具 + 1 套自动化流水线（25 工具）</strong>。<br />
    全流程本地离线运行，零云端上传，内置跨机器免解锁启动防护、Office/WPS 双引擎兼容、可视化缩略图选页与防覆盖安全输出，专为招投标、政企、财务、法务及内网办公环境打造。
  </p>
</div>

---

## 界面预览

采用全新 **Obsidian Aurora Glass**（深色）与 **Porcelain Aurora**（浅色）双色桌面设计，搭配 Bento 运行概览、矢量线性图标、虚线拖放路径区与底部实时引擎终端：

<table>
  <tr>
    <td width="50%">
      <img src="docs/assets/preview_dashboard.jpg" alt="运行概览工作台" />
      <p align="center"><sub>运行概览工作台：环境自检、高频快捷入口与实时日志</sub></p>
    </td>
    <td width="50%">
      <img src="docs/assets/preview_ocr.jpg" alt="PDF OCR 增强双引擎面板" />
      <p align="center"><sub>PDF OCR 增强：RapidOCR AI 双引擎切换与模糊扫描件增强</sub></p>
    </td>
  </tr>
</table>

---

## 核心亮点

- **新一代多进程离线 AI OCR（PP-OCRv5/v6 + 自动纠偏 + 模糊增强）**
  - 默认内置 **RapidOCR v3（PP-OCRv6 随包全离线 / 支持 PP-OCRv5 与外置高精度模型 `runtime/rapidocr_models/`）**，异常自动回退 PP-OCRv4 与 **Tesseract (OCRmyPDF)**。
  - **多进程页级并发加速**：多页 PDF 自动按 CPU 核心数并发渲染与推理，彻底突破单线程瓶颈；内置 **OpenCV 模糊增强管线**（超分 + 保边去噪 + CLAHE + 非锐化掩模）与 **0.5°~12° 倾斜自动纠偏**，并通过 **PyMuPDF `render_mode=3` 无损透明文本层** 保留原版面清晰度。
- **招投标全链路防废标实战套件（v2.8.0 全面强化）**
  - **标书防废标体检与脱敏**：一键扫描 `.docx` / `.pdf` 的旧项目串标黑名单词、必查要素、未填占位符、修订/批注/隐藏文字、元数据、低清图片 DPI、空白页，**新增中文大写与小写金额高精度换算核验 + 投标总价/工期/质保期/有效期跨章节一致性核查（自动识别 `1年 == 12个月`、`万元 == 元` 等价换算）** 与规则方案本地持久化保存；纯本地一键脱敏保护电子公章与书签。
  - **评标索引自动定位与页码校准**：按关键词清单（支持 `|` 同义词与 `+` 同页组合）一键反查定稿 PDF 页码并导出 Excel；直接导入 Word/Excel「详见第 XX 页」索引表自动核验错位并一键回填校准（保原样式、原文件零改动）。
  - **多文档 Word 批量换皮替换**：纯 OOXML 跨 `<w:r>` 保格式替换（正文/表格/页眉页脚/文本框/脚注），单遍最长优先防链式串改，支持只读预演、项目映射方案保存与变更明细表导出。
  - **扫描件保红章漂白、证照 A4 拼版、PDF 骑缝章与书签批量工具**：手机拍灰底证照一键漂白同时保留鲜红公章；身份证/资质证书支持 A4 2合1/4合1 居中拼版；PDF 支持自动切片加盖骑缝章（自动抠白底 + 全旋转页精准贴边）与任意页码范围加印；PDF 目录书签支持文本批量编辑、页码整体平移、自动识别章节生成与导出 Excel 目录表。
- **交付级 Word 批量排版规整与 Office/WPS 双引擎兼容**
  - 自动读取本机 Windows 已安装的全部中/西文字体，支持 **标题 1~6、正文、表格全字段真下拉自由选字体与完整中式字号**、一键批量套用字体到全部标题或全文、保存/管理多个个人自定义排版方案（同步联动自动化流水线），并提供标题扫描预览、伪标题智能提升，以及 **跨页重复表头、禁止行跨页断行、表宽自适应版心、行内插图等比居中、动态页眉与 `PAGE`/`NUMPAGES` 域页码（首页跳过）及可选 COM 目录刷新**；全部 Office 自动化工具均支持 **Microsoft Office → WPS Office 自动回退**。
- **PDF 可视化缩略图选页与自动化流水线**
  - `PDF 精准拆分`、`PDF 精准换页` 与 `空白页智能清理` 均支持 **分页按需加载 PDF 缩略图**，可视化点选页码范围或勾选确认要删除的空白页，告别盲猜页码。
  - 内置 **自动化一键流水线**（提供「Word 固化归档流」「扫描件归档流」「标书装订交付流」「受限扫描件解密识别流」四大预设及自由组合，原生串联 `Word 排版规整 → Office 转 PDF → PDF 转图片 → 图片合成 PDF → AI OCR → 瘦身`，跨转图/合图自动无损保留原 PDF 目录书签与页内跳转链接），所有中间步骤在隔离临时区流转，绝不污染原目录。
- **按图片清晰度智能分级压缩**
  - 自动分析 PDF / Word 内每张图片的视觉锐度（Laplacian + Tenengrad）、有效 DPI 与字节密度，自动区分「高清冗余」「普通」「低清保护」三级：高清大图重点瘦身，模糊/低清扫描图重点保护，并具备防膨胀机制。
- **跨机器开箱即用与原文件绝对安全防护**
  - 内置 Windows Mark-of-the-Web（`:Zone.Identifier`）自动解锁与 `QuanMoDoc.exe.config`（`loadFromRemoteSources`），彻底杜绝解压后 `.NET` 拦截 `Python.Runtime.dll` 报错；只读安装目录自动将日志与配置回退至 `%LOCALAPPDATA%\QuanMoDoc\logs`。
  - 全部导出均经由 [`safe_output.py`](safe_output.py) 原子发布，绝不覆盖用户同名原文件；空白页清理修改前自动创建独立 `.blankbak` 备份。
- **现代化工作台交互体验**
  - 支持深色/浅色双主题记忆、**侧边栏折叠为窄图标栏**、**弹窗式 `Ctrl + K` 命令面板**（支持收藏置顶与最近使用）、**首页智能拖放识别推荐横幅**、多文件自由排序队列、实时进度条与一键安全中止、结果一键打开及接力流转。

---

## 24 项办公工具 + 自动化流水线全览

### 自动化编排（1 项）

| 工具 | 支持格式 | 核心能力 |
| :--- | :--- | :--- |
| **自动化流水线** | `.pdf` / `.doc` / `.docx` / `.xls` / `.xlsx` / 图片（多文件队列 / 文件夹） | 一键串联 Word 排版规整、解密、Office 转 PDF（批复用单一 COM 实例提速）、PDF 外链相对化修复、清空白、PDF 转图片、图片合成 PDF（自动保留原书签与页内跳转链接）、去黑边/漂白、合并、页码/水印/骑缝章（支持跳过前 N 页与面板同步）、AI OCR、瘦身与标书脱敏清理；隔离临时区运行、原文件零污染 |

### 文档处理（17 项）

| 工具 | 支持格式 | 核心能力 |
| :--- | :--- | :--- |
| **标书防废标体检与脱敏** | `.docx` / `.pdf`（单文件 / 文件夹） | 9 维废标风险排查（**新增金额大小写精准换算核验、投标总价/工期/质保期/有效期跨章节一致性核查** + 旧项目串标词、必查要素、未填占位符、修订/批注/隐藏文字、元数据残留、低清 DPI、空白页）+ 规则方案保存 + 3 页签着色 Excel 报告 + 纯本地脱敏（保公章与书签） |
| **Word 批量替换** | `.docx`（单文件 / 文件夹 / 递归） | 纯 OOXML 跨 Run 样式保真批量换皮（覆盖正文/表格/页眉页脚/文本框/脚注），单遍最长优先杜绝链式串改，支持只读预演扫描、项目映射方案持久化与 Excel 替换明细表 |
| **评标索引与页码校准** | 定稿 `.pdf` + 关键词 / `.docx` / `.xlsx` 索引表 | 按关键词（支持 `\|` OR / `+` AND 与偏移换算）一键反查定稿 PDF 页码导出索引表；支持导入已有「详见第 XX 页」Word/Excel 表格自动核验错位并一键回填校准（保格式、零覆盖） |
| **PDF 书签工具** | `.pdf`（单文件） | 读取书签树为缩进文本批量编辑、无损保留富书签整体页码平移（+N/-N）、无书签 PDF 智能识别多级章节自动生成（自动跳过目录点状引导线）及导出带起止页码/页数的 Excel 目录索引表 |
| **Word 排版规整** | `.docx` / `.doc`（单文件 / 文件夹） | 交付级批量规整：自动读取本机系统字体下拉自由选字（支持一键批量应用与个人方案保存）、H1–H6 多级标题、正文、表格跨页重复表头/防断行/版心自适应、行内插图等比居中、动态页眉页码（首页跳过）与可选 COM 刷新目录 |
| **PDF 合并与整理** | `.pdf`（多文件队列 / 跨目录 / 文件夹） | 支持 **HTML5 真拖拽排序、一键自然排序与实时页数/体积预估**，自动生成并安全保留目录书签层级，支持统一旋转与 **双面装订偶数页自动补白** |
| **PDF 水印与页码** | `.pdf`（单文件 / 文件夹） | 标书快捷预设、中文斜角文字/PNG 印章（居中/平铺/四角定位/底层模式）、**自动切片骑缝章（自动抠白底 + 分册合并 + 全旋转页精准贴边）**、**任意页码范围加印** 与跳过前 N 页自动页码装订 |
| **PDF 外链修复** | `.pdf`（单文件 / 文件夹 / 递归） | 将绑死本机盘符的外部超链接（商品图片/附件/关联 PDF）一键转为 **跨电脑通用相对路径**（PDF 1.7 中文 UTF-16BE `/UF`），支持 PDF `/GoToR` 站内跳转保页码、子目录智能重定位、前置扫描预览与 Excel 断链体检报告，严格保护网页链接/页内跳转并拦截高危可执行程序 |
| **PDF 提取 Word** | `.pdf`（单文件 / 文件夹） | 支持「可编辑排版还原」与「纯图防串行高保真」双模式，自由设定 DPI |
| **空白页智能清理** | `.doc` / `.docx` / `.pdf`（支持递归） | 支持 **PDF 缩略图预览勾选删除** 与可选 **扫描件空白背面检测**，Word 热点短路加速，保守保护分节符/含对象页并自动创建 `.blankbak` 备份 |
| **扫描件去黑边** | `.pdf`（单文件 / 文件夹） | OpenCV 灰度轮廓精准去黑边 + **新增保红章去灰底漂白（轻度/标准/强力，去手机拍阴影同时保留鲜红公章与原目录书签）**，完整兼容旋转页面与带框表格保护 |
| **PDF 精准换页** | `.pdf` + 图片（含 WebP）/ PDF | 支持 **缩略图点选目标页**、页码范围、文件名自动映射与多版本批量生成；JPEG 原流直嵌防膨胀，自动保留书签与跨页链接 |
| **PDF 精准拆分** | `.pdf`（单文件 / 文件夹） | 支持 **按每卷体积上限（MB）自动分卷**、缩略图点选起止范围、定长/平均拆分，全程保留对应目录书签 |
| **Word 目录拆解** | `.doc` / `.docx` | 极速扫描大纲标题层级（支持自定义继承样式与 WPS 自动回退）并推荐最佳级别，无损保留字体表格样式 |
| **Word 批量合并** | `.doc` / `.docx` 文件夹 | 自然数字排序无剪贴板 `InsertFile` 合并，支持可选文件名一级标题、分页符/分节符（断开页眉继承保横向页）/无缝拼接与刷新目录域 |
| **PDF 权限解密** | `.pdf`（单文件 / 文件夹） | 独立子进程隔离执行，解除打印/复制/编辑限制，支持安全/快速双模式及打开/权限密码 |
| **文档极限瘦身** | `.pdf` / `.doc` / `.docx`（支持批量） | 智能清晰度分级压缩 + 多线程加速 + 中文路径 ASCII 暂存 Ghostscript 兜底 + Word 内存极速估算，加密 PDF 提前友好提示，自动防膨胀 |

### 转换与识别（7 项）

| 工具 | 支持格式 | 核心能力 |
| :--- | :--- | :--- |
| **PDF OCR 增强** | `.pdf`（单文件 / 文件夹） | **RapidOCR (PP-OCRv5/v6)** 多进程并发 + **OpenCV 模糊/纠偏增强** + **Tesseract** 双引擎，无损生成双层可搜索 PDF |
| **通用 OCR 提取** | JPG / PNG / BMP / WebP / 多页 TIFF / 扫描 PDF | 批量识别图片与扫描件文字，按阅读顺序导出 `.txt` / `.md` / `.docx`，前端即时预览并一键复制 |
| **图像转 PDF** | JPG / PNG / BMP / WebP / 多页 TIFF | 自然排序合并，自动校正 EXIF 与保留 300-DPI 元数据，**新增证照标准 A4 1合1 / 2合1 / 4合1 居中拼版 + 拼版前保红章去灰底漂白** |
| **Office 转 PDF** | `.doc` / `.docx` / `.xls` / `.xlsx` | 调用本地 Office / WPS 原生引擎批量导出，支持修订/批注预警、内审保留标记、Excel 宽表一页宽、递归与书签模式、PDF/A 归档及 COM 崩溃自恢复 |
| **PDF 转图片** | `.pdf`（单文件 / 文件夹） | 遵循 CropBox 裁剪框与旋转角度精准渲染高清 JPG，写入真实 DPI 元数据 |
| **发票自动提取** | 电子发票 PDF / 扫描件 / 图片 | 自动解析电子票并回退 RapidOCR 识别（支持 EXIF 与 180° 倒置智能重试），支持红字负发票与去重汇总 Excel |
| **文档差异比对** | `.docx` / `.xlsx` / `.pdf` | Word（含页眉页脚与合并表格去重）、Excel（值与公式）及 **PDF（招标初版 vs 补遗澄清）** 全格式比对，自动清洗非法字符并生成着色换行报告 |

---

## 快速开始

### 方式一：下载开箱即用版（推荐）

普通用户可直接前往 [Releases](https://github.com/qunquanrui-coder/nmdgjh/releases) 下载最新 Windows x64 压缩包，解压后双击运行 **`QuanMoDoc.exe`** 即可使用，无需配置 Python 环境。

### 方式二：源码运行

**运行环境要求**：
- Windows 10 / 11 x64
- Python 3.10 或 3.11
- Microsoft Office 或 WPS Office（仅 Word / Excel 原生 COM 相关功能需要）
- 仓库已内置 `Ghostscript/`、`poppler_bin/`、`runtime/Tesseract/` 运行时资源

```bash
# 1. 克隆仓库
git clone https://github.com/qunquanrui-coder/nmdgjh.git
cd nmdgjh

# 2. 安装 Python 依赖
pip install -r requirements.txt

# 3. 启动桌面程序
python main.py
```

运行日志自动写入 `logs/app.log`（5MB 自动轮转），未捕获崩溃信息追加记录至 `crash_log.txt`。

---

## 测试与打包

### 运行自动化回归测试

项目内置 **163 项自动化单元测试**（位于 `tests/` 目录），全面覆盖 v2.8.0 招投标全链路实战套件（标书大小写金额换算与关键参数跨章节一致性、多文档 OOXML 样式保真批量换皮替换、评标索引定位与 Word/Excel 页码校准、扫描件保红章去灰底漂白与证照 A4 拼版、PDF 骑缝章全旋转页精准切片与任意页码范围、PDF 书签整理/平移/自动识别与 Excel 导出）、PDF 外链相对化修复与断链体检、交付级 Word 排版与系统字体枚举、Office/WPS COM 回退、PP-OCRv5/v6 多进程并发/纠偏识别、自动化流水线跨转图无损保留书签与页内链接、输出防覆盖保护及前后端契约校验：

```bash
python -m unittest discover -s tests -p "test_*.py" -v
```

### 打包 Windows 独立发布包

```bash
python build_modern.py
```

打包脚本将通过 PyInstaller 构建独立目录，同步前端资源与全部本地运行时（`Ghostscript/`、`runtime/`、`poppler_bin/`、`pythonnet` / `clr_loader` 及 `rapidocr` 离线 ONNX 模型），自动生成 `QuanMoDoc.exe.config` 并校验关键产物完整性后发布至 `dist/QuanMoDoc/`（若存在旧版构建将自动备份为 `QuanMoDoc_previous`）：

```text
dist/
└─ QuanMoDoc/
   ├─ QuanMoDoc.exe
   ├─ QuanMoDoc.exe.config
   ├─ web/
   ├─ Ghostscript/
   ├─ runtime/
   └─ poppler_bin/
```

---

## 项目架构

```text
nmdgjh/
├─ .github/workflows/      # GitHub Actions 自动测试、打包与 Release 流程
├─ docs/assets/            # 品牌图标与界面预览图
├─ Ghostscript/            # 内置 Ghostscript 运行时
├─ poppler_bin/            # 内置 Poppler 运行时
├─ runtime/                # 内置 Tesseract 及中英文语言包（支持 rapidocr_models/ 外置模型）
├─ tests/                  # 163 项自动化回归测试套件
├─ web/                    # 本地桌面前端（Obsidian Aurora Glass 界面与交互）
├─ main.py                 # pywebview 桌面入口、freeze_support、MOTW 解锁与拖拽绑定
├─ app_api.py              # API 路由、模块按需懒加载、全局/COM 锁、缩略图与环境自检
├─ bridge.py               # 前后端双向桥接、取消信号与子进程托管
├─ com_office.py           # Microsoft Office → WPS Office COM 统一调度与安全打开层
├─ safe_output.py          # 非覆盖式原子输出与独立目录辅助层
├─ build_modern.py         # PyInstaller Windows 一键打包脚本（含 .NET 配置与产物校验）
├─ core_*.py               # 25 个独立业务与自动化流水线核心模块
├─ quanmodoc_icon.ico      # 泉墨工坊多分辨率高清应用图标
├─ requirements.txt        # Python 依赖清单
├─ CHANGELOG.md            # 版本更新日志
├─ LICENSE.MD              # 源码授权说明
├─ README_LICENSE.md       # 授权摘要
└─ EULA.md                 # 官方发布版最终用户许可协议
```

### 技术栈

- **桌面与前端**：`pywebview`、HTML5 / CSS3（Obsidian Aurora Glass）、原生 ES6 JavaScript
- **PDF 引擎**：`PyMuPDF (fitz)`、`pypdf`、`pikepdf`、`pdfplumber`、`pdf2docx`、`img2pdf`
- **Office 自动化**：`pywin32`、`comtypes`、`python-docx`、`openpyxl`、`pandas`
- **AI OCR 与图像处理**：`RapidOCR v3 (ONNX Runtime / PP-OCRv5/v6)`、`OCRmyPDF`、`Tesseract`、`OpenCV`、`Pillow`、`NumPy`
- **工程化与打包**：`PyInstaller`、`unittest`、`GitHub Actions`

---

## 授权说明

> 公开仓库 **不等于** 开源授权，请在使用前仔细阅读相关条款。

- 本仓库源代码未采用开源许可证授权，详见 [`LICENSE.MD`](LICENSE.MD) 与 [`README_LICENSE.md`](README_LICENSE.md)。
- 作者官方发布的打包程序（`QuanMoDoc.exe` 等）可按 [`EULA.md`](EULA.md) 免费下载安装并用于个人及组织内部合法办公使用。
- 如需源码授权、商业使用、二次分发、白标 / OEM 或定制开发合作，请先联系作者获取书面许可。
- 本项目包含或调用的第三方组件（如 RapidOCR、Tesseract、PyMuPDF、Ghostscript 等）仍分别适用其各自开源许可证与使用条款。
