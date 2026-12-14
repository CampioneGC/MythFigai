# MythFigai

> **图片转 Word / PPT 原生公式神器，理工科福音！**
>
> 截图识别、所见即所得可视化编辑、一键插入 Microsoft Word & PowerPoint 原生可编辑公式（OMML），并且支持**点击文档中已插入的公式自动回读、直接可视化修改并原位更新**。

---

## 核心亮点

| 能力 | 说明 |
| --- | --- |
| **图片 / 截图 → 原生公式** | 拖入图片或直接 `Ctrl+V` 粘贴截图即可识别，内置 **本地离线 OCR（RapidLatexOCR，CPU 可跑、免费不联网）**，同时支持 OpenAI 兼容视觉大模型与 Mathpix |
| **所见即所得可视化编辑** | 内置离线 MathLive 可视化公式编辑器：鼠标点哪里改哪里（`/` 自动变分式、`^` 上标、`_` 下标），**不用手写 LaTeX**；同时也保留折叠式 LaTeX 源码双向联动 |
| **点击已插公式原位修改** | 在 Word / PowerPoint 中单击已插入的公式，插件右侧自动回读并在可视化编辑器中打开，改完一键「更新此公式」原位替换，不丢位置、不丢编号 |
| **原生 Office 公式（OMML）** | 插入的是 Word / PowerPoint 自己的原生公式对象，不是模糊图片也不是老式 OLE 对象，换电脑无需装插件也能正常显示与双击编辑（PPT 另提供高清透明 PNG 模式） |
| **Word & PowerPoint 双端通用** | 一套清单同时注册 Word 和 PowerPoint：支持独立公式、行内公式、自动右对齐编号、PPT 字号/颜色自定义、常用符号与矩阵模板面板 |

---

## 快速开始（Windows）

### 环境要求

- **操作系统**：Windows 10 / 11
- **Office**：Microsoft Word / PowerPoint 2019、2021 或 Microsoft 365（桌面版）
- **Python**：3.10+（用于本地 OCR 与 PPT 原生公式注入服务）
- **Node.js**：18+（构建前端界面与生成本地 HTTPS 开发证书）

### 1. 安装依赖并构建

```powershell
# 1) 安装前端依赖并构建 dist/
npm install
npm run build

# 2) 生成并信任本地 HTTPS 开发证书（Office 加载项必需）
npx office-addin-dev-certs install

# 3) 创建 Python 虚拟环境并安装 OCR / 服务依赖
python -m venv .venv-ocr
.venv-ocr\Scripts\python.exe -m pip install -r server\requirements.txt

# 4) 下载本地离线公式 OCR 模型（约 180 MB，来自 ModelScope）
.venv-ocr\Scripts\python.exe server\download_models.py
```

### 2. 启动本地服务

双击根目录的 [`start.bat`](start.bat)（等价于运行 `.venv-ocr\Scripts\python.exe server\app.py`）：

- 检测到本地开发证书后会自动以 `https://localhost:8765` 启动。
- **使用插件期间请保持该窗口开启**。

### 3. 注册插件到 Word & PowerPoint（一次性）

双击 [`register-addin.bat`](register-addin.bat)，或运行：

```powershell
powershell -ExecutionPolicy Bypass -File scripts\sideload.ps1
```

脚本会请求一次管理员权限，将 `addin-catalog` 创建为仅对当前用户可读的本机共享文件夹（`\\<计算机名>\MythFigaiAddin`），并写入 Office 受信任加载项目录。

随后**完全退出 Word / PowerPoint 再重新打开**：

1. 点击 **插入 → 加载项（我的加载项）→ 共享文件夹**；
2. 选中 **MythFigai 公式** → 点击 **添加**；
3. Word 与 PowerPoint 功能区均会出现「公式」选项卡，点击 **插入公式** 即可呼出右侧任务窗格。

> - **卸载注册**：`powershell -ExecutionPolicy Bypass -File scripts\sideload.ps1 -Uninstall`
> - **证书续期**：本地开发证书默认有效期 30 天，到期后重新运行 `npx office-addin-dev-certs install` 即可。

---

## 使用说明

- **可视化直接编辑**：在「公式编辑」页点击编辑框即可像公式编辑器一样直接输入与点选修改，或点击下方常用符号/矩阵/分段函数模板；按 `Ctrl+Enter` 插入独立公式，`Ctrl+Shift+Enter` 插入行内公式。
- **截图识别公式**：切到「图片识别」页，直接 `Ctrl+V` 粘贴截图或拖入图片 → 识别完成后直接在下方可视化公式框里点改微调 → 一键插入文档。
- **点击已有公式修改**：
  - **Word**：直接点击文档里已插入的公式（含旧版插件或手工 `Alt+=` 创建的原生公式），右侧会自动回读并进入修改状态，改完点 **更新此公式** 原位替换。
  - **PowerPoint**：点选幻灯片中插入的公式框（或高清图公式），右侧自动回读，改完点 **更新此公式** 按原坐标原位替换。
- **公式编号**：勾选「编号」后插入独立公式会自动生成居中公式 + 右对齐编号，编号格式可在「设置」页自定义。

---

## OCR 引擎对比

| 引擎 | 费用与隐私 | 适用场景 |
| --- | --- | --- |
| **本地离线模型（默认）** | 完全免费、不联网、隐私安全 | 教材/论文/PDF 印刷体公式，开箱即用 |
| **视觉大模型（OpenAI 兼容）** | 需自行配置 API Key | 手写公式、模糊拍照、复杂多行矩阵；兼容硅基流动 / 通义 / OpenAI / Ollama |
| **Mathpix** | 需 Mathpix 账号 | 学术排版最高精度识别 |

---

## 技术原理与目录结构

```text
图片截图 ──OCR──┐
                ▼
可视化编辑 (MathLive) ⇄ LaTeX ──MathJax──▶ MathML ──mml2omml──▶ OMML ──▶ Word / PPT 原生公式
      ▲                                                                        │
      └─────────────────── 点击文档公式自动回读 (omml2tex / Shape Tags) ─────────┘
```

```text
manifest.xml                Office 插件清单（同时支持 Word & PowerPoint）
addin-catalog/manifest.xml  本地共享目录侧载副本
start.bat                   一键启动本地 HTTPS 服务
register-addin.bat          一键注册 Word / PowerPoint 加载项
public/
  icons/                    MythFigai 矢量与多尺寸 PNG 图标
  mathlive-fonts/           MathLive 离线数学字体（无外网依赖）
src/
  core/
    tex.ts                  LaTeX → MathML（MathJax）
    mml2omml.ts             MathML → Office OMML 转换器
    omml2tex.ts             Office OMML → LaTeX 反向解析器（点击公式回读核心）
    ooxml.ts                Word flat OPC 封装与不可见内容控件标记
    xml.ts                  轻量 XML 解析器
  word/insert.ts            Word 插入、选区回读与原位替换逻辑
  ppt/                      PowerPoint 原生公式注入客户端与高清透明 PNG 渲染
  components/
    VisualEditor.tsx        MathLive 所见即所得可视化公式编辑器
    ImagePanel.tsx          图片拖拽/粘贴截图识别与可视化二次编辑面板
    SymbolPalette.tsx       常用数学结构与符号模板面板
    SettingsPanel.tsx       编号、OCR 引擎与接口设置
server/
  app.py                    FastAPI 服务（静态托管、OCR 接口、PPT 注入/回读接口）
  ocr_engine.py             本地 RapidLatexOCR（ONNX Runtime）推理引擎
  ppt_insert.py             PowerPoint 原生 OMML 注入、Shape Tags 读写与原位替换
  download_models.py        离线 OCR 模型下载脚本
scripts/
  sideload.ps1              Windows SMB 共享目录与 Office 受信任目录注册脚本
tests/
  converter.test.ts         LaTeX ⇄ OMML 往返与隐藏控件单元测试
```

---

## 开发与测试

```powershell
npm test        # 运行 LaTeX / OMML 转换与往返单元测试（Vitest）
npm run build   # TypeScript 类型检查 + Vite 生产构建
npx office-addin-manifest validate manifest.xml
```

---

## 开源协议

本项目基于 [MIT License](LICENSE) 开源，欢迎 Star、Fork 与 PR！
