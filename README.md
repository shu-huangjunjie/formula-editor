# Formula Editor (Rust Native)

原生 Microsoft Word / PowerPoint 公式编辑器与命令行工具（纯 Rust 引擎，**零 Python 依赖**）。

- **原生单文件二进制**：`formula-editor.exe` 同时提供 Windows **x64** 与 **ARM64** 原生版本，内置 React + MathLive 交互界面与 WebView2 预热守护进程，在 Word / PowerPoint 中点击功能区按钮毫秒级弹出。
- **纯 Rust LaTeX ↔ OMML 引擎**：零 Pandoc、零 Python、零 `.venv`，原生支持 Times New Roman / Symbol / MT Extra / STIX Two Math 学术排版，并自动注入零宽隐藏 `<m:phant>` 正体锚点彻底消除 Word 大括号/根号/求和号斜体串扰。
- **章节编号与交叉引用**：原生支持右编号 `(1)`、章节编号 `(1.1)`（手动 `SEQ Chapter` 或 `标题 1` `STYLEREF 1 \s`）、动态 `REF` 交叉引用与一键刷新编号。
- **化学公式 ChemType**：内置 `\ce{...}` 与 `\pu{...}` 编译器，支持配平系数、上下标电荷、可逆反应箭头与反应条件标注。
- **文档体检与一键批量排版**：检测全文字体/字号不统一、失效交叉引用、旧版 MathType/OLE 公式对象，并支持一键统一重排。
- **GitHub Releases 在线自动更新**：按当前 CPU 架构（`x64` / `arm64`）自动拉取 `latest.json`，校验 SHA-256 哈希并原子替换本地程序。

> **归档说明**：原 Python v0.2.0 版本代码已完整归档至 [`archive/python-v0.2.0`](https://github.com/shu-huangjunjie/formula-editor/tree/archive/python-v0.2.0) 分支与 `v0.2.0-python-archive` 标签。

## 安装（Windows x64 / ARM64）

前往 [GitHub Releases](https://github.com/shu-huangjunjie/formula-editor/releases) 下载对应架构的安装程序：

- **x64 安装版**：`FormulaEditor-0.3.0-Windows-x64-Setup.exe`
- **ARM64 安装版**：`FormulaEditor-0.3.0-Windows-arm64-Setup.exe`
- **绿色便携版**：`FormulaEditor-0.3.0-Windows-x64-portable.zip` / `FormulaEditor-0.3.0-Windows-arm64-portable.zip`

双击 `Setup.exe` 即可在数秒内完成安装并自动注册 Word / PowerPoint 功能区插件（**无需安装 Python**）。

## 命令行快速示例

```powershell
# 启动独立可视化编辑器
.\formula-editor.exe ui

# 向 Word 文档插入带章节编号与书签标签的 Navier-Stokes 方程
.\formula-editor.exe insert --file ns.docx --latex "\rho \left( \frac{\partial \mathbf{u}}{\partial t} + \mathbf{u} \cdot \nabla \mathbf{u} \right) = -\nabla p + \mu \nabla^2 \mathbf{u} + \rho \mathbf{g}" --layout display --numbered --chapter 2 --label eq_ns

# 插入交叉引用、列出公式、文档体检与一键批量排版
.\formula-editor.exe ref --file ns.docx --label eq_ns --prefix "见公式 "
.\formula-editor.exe list --file ns.docx
.\formula-editor.exe diagnose --file ns.docx --font "Times New Roman" --font-size 12
.\formula-editor.exe format-all --file ns.docx --font "Times New Roman" --font-size 12

# 检查并应用 GitHub Releases 在线更新
.\formula-editor.exe update --check
.\formula-editor.exe update
```

## 从源码构建

需要 Rust（1.80+，安装 `x86_64-pc-windows-msvc` 与 `aarch64-pc-windows-msvc` 目标）与 Node.js（20+）：

```powershell
# 1. 构建前端到 assets/static/
cd web
npm install
npm run build
cd ..

# 2. 运行全部单元测试与集成测试
cargo test

# 3. 打包双架构 x64 + ARM64 安装包、便携包与 latest.json
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\build-release.ps1 -SkipWebBuild
```
