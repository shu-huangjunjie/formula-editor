# Formula Editor

面向 Windows 桌面版 Word、PowerPoint 和自动化 Agent 的公式编辑器。编辑器、公式转换和文件处理均在本机运行。输入 LaTeX 或 Presentation MathML，输出 Office 可继续编辑的原生公式（OMML）。

## Word 和 PowerPoint 功能区

Windows 桌面版 Word 和 PowerPoint 的 **Formula Editor** 选项卡包含插入、编辑和公式格式控件。

- Word 的 **行内公式** 在光标处插入，公式与两侧文字在同一段落。**段间公式** 另起一行并居中。**右编号公式** 在居中公式右侧添加括号编号，如 `(1)`、`(2)`；**章节编号公式** 支持 `(1.1)`、`(2-1)` 等按章编号（支持手动 **章节分隔** `SEQ Chapter` 或与 **标题 1** 联动的 `STYLEREF 1 \s`），并自动创建 Word 书签。点击 **插入交叉引用** 可在正文中插入可点击跳转的 `REF` 域（如 `式 (1.1)`），调整顺序后点 **更新编号与引用** 即可同步全部公式编号与正文引用。
- PowerPoint 的 **插入公式** 将可编辑的公式文本框插入当前幻灯片。
- Word 与 PowerPoint 功能区均新增 **文档体检** 按钮，可在不修改当前打开文档的前提下排查字体/字号不一致、运算符缺少留白、编号与交叉引用过期/断链、旧版 MathType OLE 对象以及疑似公式图片。
- 新公式在 Word、PowerPoint、独立编辑器和 `formula insert` 中默认使用 **Times New Roman，12 磅**。可以在功能区或编辑窗口更改字体和字号，也可以选择已保存的样式模板。打开已有公式时，编辑器会读取该公式的格式。
- Word 的右编号（含两侧括号）随公式的字体和基准字号一起更新。光标放在公式或编号上都可以使用 **应用到选中公式**。旧文档里的右编号可以点击 **更新公式编号**，按各自公式的字体和字号同步。
- 选择 **Times New Roman** 时，拉丁变量、数字、函数名和公式中的普通文字使用 Times New Roman。希腊字母和常用数学符号（如 α、ρ、∇、∂、×、=）使用 **Symbol**，特殊符号（如 ⋯、⋮、⋱、↦、∓）使用 **MT Extra**。Word、PowerPoint、CLI 和样式模板共用这套规则。要更新已有公式，在功能区选择 Times New Roman 和所需字号，再点 **应用到选中公式**。
- Word 和 PowerPoint 共用运算符间距规则。主公式中的等号两侧自动留白。12 磅时，二元加减号（如 `a+b`、`a-b`）每侧约留 2.7 磅，点乘和叉乘（如 `∇·E`、`∇×B`）每侧约留 2 磅，间距随字号缩放。负号（如 `x=-y`）、上下标和求和下限（如 `n=1`），以及隐式乘法（如 `2xy`、`μ₀ε₀`）保持紧凑。编辑已有公式或点击 **应用到选中公式** 即可重排，CLI 读回的 LaTeX 保留原来的数学内容。[MathML Core 运算符间距表](https://www.w3.org/TR/mathml-core/#operator-dictionary-human)
- **一键批量排版** 处理当前 Word 文档或整份演示文稿中的原生公式，采用 Times New Roman、Symbol、MT Extra 和上述间距。字号取功能区的当前值，初始为 12 磅。Word 中的行内与段间布局、右侧编号域，以及 PPT 中的文本框、表格和右侧编号均保留。处理完成后按钮会短暂显示公式数量，修改可随文档一起保存。
- 程序会检查本机的字体字符表。Symbol 或 MT Extra 缺少的数学字形优先使用随附的 STIX Two Math，例如 Symbol 缺少的希腊字母变体 ϵ。带上下限的求和、积分、根式和伸缩括号保持 Office 原生结构，外形由 Office 数学引擎绘制。上下标随公式的基准字号缩放。
- **编辑选中公式** 读取所选 Office 原生公式。在 Word 中可将光标放入公式；在 PowerPoint 中可选择仅含一个公式的文本框，或在同一文本框中点入指定公式。点击 **应用修改** 在原位置更新，点击 **取消** 或关闭弹窗即可返回文档。

公式弹窗按需启动，无须先运行 `formula ui`。PowerPoint 读写公式会使用系统剪贴板。截图、公式图片和旧版 MathType OLE 对象不支持原位编辑。

跨电脑编辑时，目标电脑也需要安装相应的字体。程序使用 Windows 和 Office 提供的 Times New Roman、Symbol 和 MT Extra。功能区安装脚本会为当前 Windows 用户安装开源的 STIX Two Math。只安装 CLI 时，可运行 `python -m formula_editor.font_fallback` 安装这款备用字体。

Office 文件按 Symbol 和 MT Extra 的字体编码存储对应字形。公式编辑器和 `formula list` 会将它们还原为 Unicode 和 LaTeX。直接从其他程序复制纯文本可能得到字体专用编码。[Adobe Symbol 字符表](https://www.unicode.org/Public/MAPPINGS/VENDORS/ADOBE/symbol.txt) · [MT Extra 字符表](https://www-archive.mozilla.org/projects/mathml/fonts/encoding/mtextra)

备用字符索引采用 Unicode 18.0。项目随附 STIX Two Math 2.13 b171、SIL Open Font License 及 Unicode 数据许可。[Unicode 字符数据库](https://www.unicode.org/ucd/) · [STIX 官方字体](https://github.com/stipub/stixfonts/tree/v2.13b171)

从源码在其他电脑上安装时，先完成下方的环境安装和前端构建，再在项目目录运行 `.\office-ribbon\setup.ps1`。功能区使用当前用户的 COM 加载项注册、Office 主互操作程序集、.NET Framework 4.x 和 Edge WebView2 Runtime。重新打开 Office 后可见。要移除注册，运行 `.\office-ribbon\setup.ps1 -Uninstall` 后重新打开 Office。

## 独立编辑器与弹窗交互

本工作区已准备好 Python 虚拟环境。在项目目录运行：

```powershell
.\.venv\Scripts\Activate.ps1
formula ui
```

也可以直接运行 `.\formula.cmd ui`。浏览器打开本地编辑器，终端保持运行。使用 `formula ui --no-browser --port 48765` 可指定端口并打印地址。

- **快捷键与符号库**：支持 MathType 风格快捷键（`Ctrl+F` 分式、`Ctrl+R` 根号、`Ctrl+H`/`Ctrl+L`/`Ctrl+J` 上下标、`Ctrl+I` 积分、`Ctrl+Shift+S` 求和、`Ctrl+Shift+M` 矩阵、`Ctrl+Enter` 提交、`Esc` 取消），内置可实时关键词搜索的分类符号面板、可视化 `1×1`～`6×6` 矩阵构建器、经典数理模板、最近使用历史与样式模板管理（支持保存与删除）。
- **ChemType 化学公式**：支持标准 mhchem 语法 `\ce{...}` 与物理单位 `\pu{...}`（如 `\ce{2H2 + O2 ->[\Delta] 2H2O}`、`\ce{^{238}_{92}U}`、`\ce{CuSO4.5H2O}`、`\ce{CaCO3 v}`），自动以正体渲染元素符号并转为 Office 原生可编辑公式。界面内置 **化学 ChemType** 标签页提供实时预览与快捷反应模板。
- **手写与图片公式识别（OCR）**：点击顶栏 **手写 / 图片识别**，或在任意页面直接按 `Ctrl+V` 粘贴公式截图，即可通过本机离线 ONNX 引擎（`rapid-latex-ocr`）或可选自定义视觉模型 API 识别为 LaTeX 并填入画布；支持透明画布裁切、深色截图自动反相与鼠标/触控笔手写画板。
- **文档体检与批处理工作台**：独立编辑器顶部可切换到 **文档体检与批处理** 视图，上传 `.docx` 或 `.pptx` 即可查看公式清单、样式分布、旧版 OLE/图片提示、编号与引用异常，并支持单个公式原位修改或一键批量排版修复下载。

选择字体和字号后，给这组设置命名并保存为样式模板。下次打开 Word、PowerPoint 的公式窗口或独立编辑器，都可以再次选择。模板保存在当前 Windows 用户配置中。

在其他 Windows 电脑上从源码安装需要 Python 3.10+、Node.js、pnpm 和桌面 Office。先在 web 目录执行 `pnpm install --frozen-lockfile` 和 `pnpm build`，返回项目根目录后运行以下命令。

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install .
.\.venv\Scripts\formula.exe ui
```

转换器使用 Office 安装目录里的 MML2OMML.XSL。自定义安装位置可用环境变量 `FORMULA_MML2OMML` 指向该文件。

## Agent CLI

用 `formula list` 取得公式 ID 和 LaTeX，用 `formula edit` 按 ID 原位替换。两个命令都直接返回 JSON，无须打开公式编辑器。下面的 PowerShell 示例可从任意目录运行。

```powershell
$formula = 'D:\huangjunjie\tools\formula-editor\formula.cmd'
$doc = '.\notes.docx'
$items = (& $formula list --file $doc | ConvertFrom-Json).equations
$items | Select-Object id, latex, location

# 假设清单里的第二个公式是要修改的目标
& $formula edit --file $doc --id $items[1].id --latex '\frac{a+b}{2}'

# 对打开的演示文稿，按页码和文本框名找目标，再用同一活动窗口模式修改
$items = (& $formula list --active powerpoint | ConvertFrom-Json).equations
$target = $items | Where-Object { $_.location.slide -eq 3 -and $_.location.shapeName -eq '能量公式' } | Select-Object -First 1
if ($target) { & $formula edit --active powerpoint --id $target.id --latex 'E=mc^2' }
```

- `list --file` 支持 `.docx` 和 `.pptx`。清单包含 `count`、`equations`，每条含 `id`、`latex`、`text`、`location`。无法转换为 LaTeX 时，`latex` 为 `null`，仍可按 ID 修改。Word 文件的位置包含部件名、段号和段内公式序号，段号包含表格内段落。PowerPoint 的位置包含页码、形状 ID、框内公式序号，表格还会给出行、列。页码、行列和序号均从 1 开始。
- `edit --file` 默认写回原文件。加 `--output 新文件名` 可另存副本。替换沿用原公式的基准字体和字号，Word 的段落、右侧编号域及 PPT 的文本框均保留。输入可用 `--latex`、`--mathml` 或 `--stdin latex|mathml`。
- `--active word` 和 `--active powerpoint` 读取活动窗口中的未保存内容，修改后由使用者保存。活动模式使用本机桌面 Office 和已安装的 Formula Editor 加载项。PowerPoint 使用系统剪贴板，完成后返回原幻灯片。
- ID 对应此次列出的文件或活动窗口和公式内容。命令提示 ID 过期时，重新列出并按位置、内容核对即可。图片和旧版 MathType OLE 对象不计入原生公式清单。

### 批量排版已有公式

```powershell
$formula = 'D:\huangjunjie\tools\formula-editor\formula.cmd'
& $formula format-all --file '.\论文.docx' --output '.\论文-排版.docx'
& $formula format-all --file '.\汇报.pptx'
& $formula format-all --active word
& $formula format-all --active powerpoint --font-size 14
```

`format-all` 直接处理原生公式结构，无需先列 ID 或提供 LaTeX。默认基准字号为 12 磅。`--file` 默认原位写回，`--output` 写入新副本。`--active` 处理当前窗口中的内容，包括尚未保存的修改。成功时返回 JSON，`count` 是处理的公式数。已有编号的文字、顺序和位置都会保留，公式编号的字体和基准字号随公式一起更新。

### 插入新公式

```powershell
# 新建含公式的文档或单页演示文稿
formula insert --output notes.docx --latex '\frac{-b\pm\sqrt{b^2-4ac}}{2a}'
formula insert --output example.pptx --latex 'E=mc^2'

# 在已有 Word 正文第 2 段末尾追加行内公式，或在已有 PPT 第 3 页定位插入
formula insert --file notes.docx --output edited.docx --paragraph 2 --latex 'a^2+b^2=c^2'
formula insert --file slides.pptx --slide 3 --x 1 --y 2 --latex '\sum_{i=1}^{n}i'

# 在 Word 文档第 2 段后插入居中公式和右侧自动编号，变量用 14 磅
formula insert --file notes.docx --output numbered.docx --paragraph 2 --layout display --numbered --font "Times New Roman" --font-size 14 --latex '\frac{x}{y}'

# 插入打开的 Word 文档或当前 PowerPoint 幻灯片
formula insert --active word --latex 'E=mc^2'
formula insert --active powerpoint --latex '\int_0^1 x^2\,dx'

# UTF-8 标准输入适用于含有引号、换行等字符的 Agent 请求
'<math xmlns="http://www.w3.org/1998/Math/MathML"><mi>x</mi></math>' | formula insert --stdin mathml --output x.docx
```

- `insert --file` 指定已有输入文件。省略 `--output` 时生成同目录的 `名称.formula.docx` 或 `名称.formula.pptx`。目标已存在时命令报错。省略 `--file` 则创建新的文件。
- Word 默认在文末另起一段。段号从 1 开始，仅计算正文顶层段落。PowerPoint 页码从 1 开始，按演示顺序计算。坐标单位为英寸，指公式文本框左上角。
- Word 文件模式支持 `--layout inline|display` 和 `--numbered`。行内公式追加到目标段落末尾，段间公式放在目标段落之后。Word 和 PowerPoint 的文件及活动窗口模式均支持 `--font` 和 `--font-size`，字号可按 0.5 磅调整。
- `--active word` 在当前选区末端插入。PowerPoint 需要在普通编辑视图中选中目标页；插入时使用系统剪贴板。文档由用户在 Office 中保存。
- 成功时标准输出为一行 JSON，包括 `ok` 和 `output` 或 `host`。处理失败时退出码为 1，标准错误输出 JSON。命令行用法错误由 argparse 报告，退出码为 2。
- LaTeX 输入为数学表达式，支持范围取决于 latex2mathml 与 Office 转换器。可视化编辑和 CLI 文件模式支持 .docx 与 .pptx。

### 章节编号、交叉引用、化学公式、OCR 与文档体检

```powershell
$formula = 'D:\huangjunjie\tools\formula-editor\formula.cmd'

# 插入章节编号公式 (1.1) 并绑定交叉引用书签，支持 --chem 直接输入化学式
& $formula insert --file .\thesis.docx --output .\thesis.v2.docx --paragraph 2 `
  --chapter 1 --label eq:water --chem '2H2 + O2 ->[\Delta] 2H2O'

# 插入隐藏章节分隔并自动重置公式编号为下一章第 1 式，也支持 --chapter heading1 联动标题1
& $formula chapter-break --file .\thesis.v2.docx --paragraph 8 --chapter 2

# 在正文插入可点击跳转的 Word 交叉引用 (REF 域)，重排编号后自动同步
& $formula ref --file .\thesis.v2.docx --paragraph 10 --target eq:water --prefix '式 '
& $formula refresh-numbers --file .\thesis.v2.docx

# 排查单份文档或整个文件夹的公式问题；加 --fix 可一键修复字体/字号/间距/编号缓存
& $formula diagnose --file .\thesis.v2.docx
& $formula diagnose --dir .\papers --recursive --fix --output-dir .\papers-fixed
& $formula format-all --dir .\slides --recursive --font-size 14 --refresh-numbers

# 本地离线 OCR 识别公式图片、剪贴板截图或调用 Windows 原生手写数学面板
& $f ocr --image .\eq.png
& $f ocr --clipboard --insert-active word
& $f ocr --ink --insert-active word

# 向已打开的 Word 活动窗口直接插入章节编号公式（无需先保存为文件）
& $f insert --active word --chapter 1 --label eq:live1 --latex '\nabla\cdot\mathbf{E}=\frac{\rho}{\varepsilon_0}'

# 查看版本、检查 GitHub Releases 更新并本地 SHA-256 校验一键更新
& $f version
& $f update --check
& $f update
```

## GitHub 发布与本地自动更新

项目已内置参考 `prism-studio` 模式的 GitHub Releases 自动发版与本地校验更新体系，支持 Windows x64 与 ARM64：

1. **上传到 GitHub 并触发发版**：
   ```powershell
   # 同步版本号（pyproject.toml / __init__.py / web/package.json / OfficeRibbon.cs），创建并推送 v0.2.0 标签
   powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\release-tag.ps1 -Version 0.2.0 -Push
   ```
   推送 `v*` 标签后，GitHub Actions（[.github/workflows/release.yml](.github/workflows/release.yml)）会自动构建前端、运行核心测试、打包通用便携更新包 `FormulaEditor-<version>-Windows-portable.zip` + Python wheel + `SHA256SUMS-<version>.txt` + `latest.json` 并发布到 GitHub Releases。本地也可随时用 `.\scripts\build-release.ps1` 手动打包。
2. **新电脑一键安装**：解压便携包或克隆仓库后运行：
   ```powershell
   powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\install.ps1 -WithOcr
   ```
3. **本地一键检查并更新**：
   - **Web 编辑器 / 弹窗**：点击顶栏版本号按钮（如 `v0.2.0`），可配置 GitHub 仓库（默认 `shu-huangjunjie/formula-editor`）、检查更新并一键下载、校验 SHA-256、热重载 Word/PPT 功能区。
   - **Word / PowerPoint 功能区**：点击 **Formula Editor → 检查更新**。
   - **CLI**：运行 `formula update --check` 或 `formula update`（保留 `.venv` 和用户样式模板）。

## MathType 功能调研

| 工作流 | MathType 官方产品 | Formula Editor |
| --- | --- | --- |
| 公式输入 | 可视化符号与结构模板、手写、LaTeX 和 MathML；入口随版本和宿主变化 | 可视化输入、快捷键、矩阵构建器、LaTeX、ChemType (`\ce`/`\pu`)、手写画板与离线图片 OCR；CLI 另支持 MathML |
| Word | 插入、重编、默认字体和字号、转换部分已有原生公式及 MathType 7 公式 | 功能区插入/重编、行内/段间/右编号/章节编号、章节分隔、交叉引用与自动更新、一键批量排版与文档体检 |
| PowerPoint | 插入、选择并重编公式、常用公式库 My Equations | 功能区插入/原位重编、一键批量排版与文档体检、常用公式库与历史记录、CLI 精准定位 |
| 论文排版 | MathType 7 的 Word 工具支持章节编号、交叉引用和批量更新 | 顺序编号与章节编号（`SEQ Chapter` / `STYLEREF`）、书签与 `REF` 交叉引用、批量重排与文件夹批处理诊断修复 |
| 专项功能 | 手写识别、ChemType 化学编辑、旧 MathType 方程转换 | 已支持手写/截图本地 OCR 识别、ChemType 化学公式与物理单位、旧版 MathType OLE 体检定位 |

来源：[Microsoft 365 版总览](https://docs.wiris.com/en_US/mathtype-for-microsoft-365/mathtype-add-in-for-microsoft-365-overview) · [Word 指南](https://docs.wiris.com/en_US/mathtype-for-microsoft-365/get-started-with-mathtype-in-microsoft-word) · [PowerPoint 指南](https://docs.wiris.com/en_US/mathtype-for-microsoft-365/get-started-with-mathtype-in-microsoft-powerpoint) · [MathType 7 的 Office 工具](https://docs.wiris.com/en_US/mathtype-7-with-microsoft-office-2016-or-later)
