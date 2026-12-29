# MathType Studio

本地离线桌面小工具：把 **DOCX（OMML 公式）**、**LaTeX（.tex / .zip）** 和可配置前端的 **PDF** 拖入窗口，输出可编辑的 **MathType 公式 Word（`Equation.DSMT4` OLE 对象，非 Word 内置 OMML）**。

## 功能

- 拖入即转换（或点击选择文件 / `Ctrl+O`）
- 复用 `sugar-mathtype-docx` 的高质量校验链路：
  - `mathtype-rs` 将公式转换为 `Equation.DSMT4`
  - 清理小圆圈风险字符（NBSP、窄空格、零宽字符、`~`）
  - 裁剪预览透明边、按行距限高、修正基线
  - 校验源 OMML 数 = OLE 数 = 原生 MTEF 流数，残留 OMML 为 0
  - 反向导出 LaTeX 校验可读性
  - 可选 Word 打开并导出 PDF 检查版面
- LaTeX `.tex` / `.zip`：通过 `mathtype-rs docx` 直接生成 MathType 嵌入对象（可选 `school-thesis` 样张版式）
- PDF：支持配置 PDF 前端命令模板（`{input}`、`{outputDir}`），前端输出 `.docx` / `.tex` / `.zip` / `.md` 均可自动接入后续转换链路；Markdown 输出会优先按 **期刊双栏版式**重建 Word（按原 PDF 页面尺寸/页边距/正文与行距自适应重建，双栏 + 通栏图表切换、页眉页脚与期刊页码偏移、宋体/Times New Roman、标题/作者/摘要样式、居中公式与右对齐编号 `(1)…`、三线表、多子图排版、HTML 上下标、按原位置限宽插图，并清空文档作者元数据），随后清除 MinerU 常见不可解析 LaTeX（移除 `\tag{n}`、`\cfrac`→`\frac`、`\itOmega`→`\Omega`、`\varOmega`→`\Omega`、`{\cal H}`→`\mathcal{H}`、拆掉包裹希腊字母的 `\textit{...}`）并转为 MathType OLE；2 栏文档中过宽公式预览会按栏宽自动缩放；本机若存在 `E:\software\mineru\run_mineru.cmd` 会自动识别为 `mineru-local`

## 运行环境

- Windows 10/11 x64
- Python 3.11（需要 `lxml`、`olefile`、`Pillow`、`pywin32`、`PyMuPDF`、`python-docx`）
- 打包应用内置 `mathtype-rs.exe`（v1.4.0）和转换脚本；从源码构建另需 Node/Tauri CLI（项目使用静态前端，无 npm 依赖）、Rust 与 MSVC Build Tools
- Word 版面检查需要本机安装 Microsoft Word；缺少时自动跳过并保留结构/回读校验
- LaTeX / Markdown 路线需要 Pandoc（`mathtype-rs` 内部调用）

## 开发与构建

```powershell
# 运行（开发）
cargo tauri dev

# 构建 Windows 安装包（NSIS）
cargo tauri build
```

Rust/Cargo 若未加入 PATH，可临时把 `%USERPROFILE%\.cargo\bin` 加入 PATH。

## 目录结构

- `src/`：静态前端（HTML / CSS / JS，通过 Tauri global API 调用后端）
- `src-tauri/src/main.rs`：Rust 后端（环境探测、命令执行、日志/进度事件、输入路由）
- `src-tauri/resources/scripts/`：内置转换与校验脚本
- `src-tauri/resources/bin/`：内置 `mathtype-rs.exe` 及许可证
- `examples/`：测试样例

## PDF 前端配置

应用右上角设置中可填写命令模板，例如：

```text
mineru -p "{input}" -o "{outputDir}"
```

应用会自动检测 `mineru`、`magic-pdf`、`marker_single`、`docling`，以及本地 MinerU 包装脚本 `E:\software\mineru\run_mineru.cmd`（`mineru-local`）。若本机没有安装任何 PDF 解析前端，可在设置里填你常用的 CLI 或 API 包装脚本；没有 PDF 前端时建议先将 PDF 转成 LaTeX / DOCX 再拖入。

本地 MinerU 离线模型位于 `E:\software\mineru\models`，配置见 `E:\software\mineru\mineru.json`（`model-source=local`），运行脚本会自动设置 `MINERU_TOOLS_CONFIG_JSON` 和 `MINERU_MODEL_SOURCE=local`。

## GitHub 自动更新与发版（v0.2.0+）

软件内置两层更新，均通过公开 GitHub 仓库完成，不需要每次手动下载安装包：

1. **脚本热更新（秒级生效，不重装）**：仓库 `runtime/scripts/*.py` 或 `runtime/bin/mathtype-rs.exe` 更新后，GitHub Action 自动生成 `updates/runtime-manifest.json`；软件内点“更新脚本”即可下载校验并替换到 `%APPDATA%\MathTypeStudio\runtime\`（兼容旧目录 `%APPDATA%\com.sugar.mathtype-studio\runtime\`），下次转换立即使用新脚本。
2. **桌面程序更新（自动下载安装并重启）**：打 tag 发布后，GitHub Action 构建签名安装包、上传 Release 并生成 `latest.json`；软件内点“下载并安装更新”即可自动升级。

### 一次性初始化（只需做一次）

1. 在 GitHub 新建**公开**仓库（例如 `yourname/mathtype-studio`），把本项目推送上去（`main` 分支）。
2. 更新签名密钥（已生成在 `C:\Users\Y9000P\.tauri\mathtype-studio.key`，**不要提交到仓库**）：
   - 公钥已写入 `src-tauri/tauri.conf.json` 的 `plugins.updater.pubkey`
   - 在 GitHub 仓库 Settings → Secrets and variables → Actions 新建：
     - `TAURI_SIGNING_PRIVATE_KEY`：填入 `mathtype-studio.key` 文件的完整内容
     - `TAURI_SIGNING_PRIVATE_KEY_PASSWORD`：如果密钥无口令可留空或不建
   - 如果以后重新生成密钥（`cargo tauri signer generate -w <路径>`），需要同步更新 `tauri.conf.json` 里的 `pubkey` 和 GitHub Secret。
3. 打开软件 → 右上角设置 → 填写 **GitHub 仓库（owner/repo）** → 保存。若本机访问 `github.com` 不稳定，可在同一设置页填写 **更新代理**（例如 `http://127.0.0.1:3128`），仅用于更新检查与下载。

### 以后怎么提交更新

- **只改脚本/转换质量**：修改 `runtime/scripts/*.py`（与技能 `sugar-mathtype-docx/scripts` 同步）→ commit + push 到 `main` → Action 自动更新 `updates/runtime-manifest.json`；用户在软件右上角点更新按钮 → “更新脚本”即可，无需重启或重装。
- **改了界面/后端/Rust**：
  1. 同时修改 `src-tauri/Cargo.toml` 和 `src-tauri/tauri.conf.json` 的版本号（例如 `0.2.0` → `0.2.1`）
  2. 提交并打 tag：`git tag v0.2.1 && git push origin v0.2.1`
  3. GitHub Action 自动构建并发布 Release（含安装包、`.sig`、`latest.json`、便携包）
  4. 用户在软件里点更新按钮 → “下载并安装更新”即可自动升级重启

### 本地构建（带更新签名）

```powershell
$env:TAURI_SIGNING_PRIVATE_KEY = "C:\Users\Y9000P\.tauri\mathtype-studio.key"
cargo tauri build
```

构建会额外生成 `.sig` 签名文件；本地发版脚本可参考 `.github/workflows/release.yml` 中的 `scripts/make_latest_json.py` 与 `scripts/generate_runtime_manifest.py`。

## 说明

- 核心转换器为开源项目 [`mathtype-rs`](https://github.com/ouyangjiahong26/mathtype-rs)（MIT / Apache-2.0），本应用只封装工作流、校验与排版修复，不包含 MathType 字体或授权文件。
- 不覆盖输入源文件，输出为同目录 `*_MathType.docx`。
- 未在正常 MathType 环境实际双击编辑时，界面会如实注明仅验证了 OLE/MTEF、回读与渲染。
