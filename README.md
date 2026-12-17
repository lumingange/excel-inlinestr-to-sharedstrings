# ExcelFastFix（Excel 快速修复）

## 表格导入 memoQ 后字数为 0、单元格全空？

用 Excel 打开另存一次就正常？—— 文件里的单元格用了「内联字符串（inlineStr）」，翻译工具的 Excel 过滤器读不到。
本工具把 inlineStr 批量转成 sharedStrings（和 Excel 另存结果一样）：双击即用、不需要装 Excel、约 4 毫秒/文件。

把 XLSX 里存成 `inlineStr`（内联字符串）的单元格转成 `sharedStrings`（共享字符串），
解决 **memoQ「多语言分隔文本（Multilingual Delimited Text）」过滤器导入后字数为 0 / 单元格为空** 的问题。
直接改写文件结构，不依赖 Microsoft Excel。

**English:** [README_EN.md](README_EN.md)

![screenshot](docs/images/screenshot.png)

## 功能

- 找出所有 `t="inlineStr"` 单元格，把文字搬进 `xl/sharedStrings.xml`（同文去重），单元格改成 `t="s"` + 索引；兼容非常规工作表名与带命名空间前缀的 XML 标签（如 `<x:c>`/`<x:t>`）；
- `sharedStrings.xml` 不存在时自动新建，并补 `[Content_Types].xml`、`xl/_rels/workbook.xml.rels` 的声明；
- 默认保留其余内容（样式、公式、图表、合并单元格）；**不修改源文件**；
- **可选不规范表格预处理**（面向 memoQ 多语言 Excel 过滤器，默认关闭，按需勾选或通过命令行开启）：
  - **取消合并单元格并填充值**：拆开合并区域，并把左上角原值复制到拆分后的每个单元格；
  - **删除顶部空白行**：自动删掉表头上方连续空白行，让第一个非空行顶到第 1 行；
  - **跳过顶部前 N 行**：针对顶部有标题/填写说明行的文件，强制删掉前 N 行（可与删除顶部空白行组合使用）；
- **跨平台与双模式**：Windows 支持 GUI + CLI（`ExcelFastFix.exe` / `ExcelFastFix_EN.exe`），macOS / Linux / Windows 支持零依赖 Python 3 CLI（`cli/excel_fast_fix.py`），macOS 另提供双击选文件的 `mac/ExcelFastFix.command`。

## 环境要求

- **Windows**：Windows 10 / 11，.NET Framework 4.x（系统自带），运行 exe **不需要** Microsoft Excel
- **macOS / Linux（跨平台 CLI）**：Python 3（无需安装任何第三方库，不需要 Microsoft Excel）

## 快速使用

### Windows 图形界面
1. 运行 `dist\ExcelFastFix.exe`（中文界面）或 `dist\ExcelFastFix_EN.exe`（English UI）
2. 把 xlsx 文件或文件夹拖进虚线框（或「选择文件夹」/「选择文件」）
3. 选输出目录（建议与源目录分开），按需勾选「取消合并单元格并填充值」「删除顶部空白行」或设置「跳过顶部前 N 行」
4. 点「开始处理」
5. 用 memoQ 的「多语言分隔文本」过滤器导入输出目录里的文件

### macOS（zip 包）
**下载：** [`dist/ExcelFastFix-macOS-2.7.zip`](dist/ExcelFastFix-macOS-2.7.zip)（也可以下载整个仓库）。

**macOS 版不是 exe / app 安装包**；解压后请保留 `cli/` 和 `mac/` 两个目录的相对位置。

1. 确认有 `python3`：终端执行 `python3 --version`；没有的话运行 `xcode-select --install`（安装命令行工具）或从 python.org 安装 Python 3
2. 解压 zip（或下载仓库）
3. 双击 `mac/ExcelFastFix.command`；首次运行若被系统拦截：右键 → 打开，或终端执行一次 `chmod +x mac/ExcelFastFix.command`
4. 按弹窗依次选择文件/文件夹、输出位置和可选预处理项即可处理

也可以在终端直接运行 Python CLI：
```bash
python3 cli/excel_fast_fix.py --in input_dir --out output_dir --memoq-clean
```

### 命令行（CLI）模式（Windows / macOS / Linux 通用参数）
```bash
# Windows
dist\ExcelFastFix.exe --in input_dir --out output_dir --memoq-clean --overwrite

# macOS / Linux / Windows (Python 3)
python3 cli/excel_fast_fix.py --in input_dir --out output_dir --memoq-clean --overwrite

# 顶部第 1 行是表名、第 2 行空行、第 3 行才是表头时：
python3 cli/excel_fast_fix.py --in sample.xlsx --out fixed.xlsx --unmerge --skip-top-rows 1 --trim-top-empty --overwrite
```

常用参数：`--unmerge`（取消合并并填值）、`--trim-top-empty`（删除顶部连续空白行）、`--skip-top-rows N`（跳过顶部前 N 行）、`--memoq-clean`（等价于 `--unmerge --trim-top-empty`）、`--overwrite`、`--flat`。

## 背景

XLSX 单元格文本有三种存法：`t="s"`（共享字符串）、`t="str"`（公式结果）、`t="inlineStr"`（内联字符串）。
memoQ 的「多语言分隔文本」过滤器只支持前两种，**不支持 inlineStr** → 这类单元格导进来是空的（字数 0）；
部分文件导出时也会失败。飞书 / Lark 导出的 xlsx 用的就是 inlineStr。本工具在 memoQ 之外对这些文件做
inlineStr → 共享字符串 的转换。详见 [docs/CODE_NOTES.zh-CN.md](docs/CODE_NOTES.zh-CN.md)。

## 仓库结构

| 路径 | 说明 |
|---|---|
| `src/XlsxFixCore.cs` | C# 核心转换、不规范表格清洗与 CLI 入口（无第三方依赖） |
| `src/ExcelFastFix.cs` | 中文界面源码（C#，.NET Framework 4.x） |
| `src/ExcelFastFix_EN.cs` | 英文界面源码（仅界面文字和字体不同） |
| `cli/excel_fast_fix.py` | 跨平台 Python 3 CLI（零第三方依赖，支持 macOS / Windows / Linux） |
| `mac/ExcelFastFix.command` | macOS 双击启动脚本（调用系统文件选择弹窗） |
| `tests/test_excel_fast_fix.py` | 回归测试脚本（覆盖 `mc:Ignorable`、合并单元格填值、删行等） |
| `dist/ExcelFastFix.exe` | 中文界面成品 |
| `dist/ExcelFastFix_EN.exe` | 英文界面成品 |
| `dist/ExcelFastFix-macOS-2.7.zip` | macOS 版打包（`cli/` + `mac/` + 样例 + `README-macOS.md`；需要 Python 3） |
| `build.ps1` / `build.bat` | 编译脚本（.NET Framework 4.x `csc`） |
| `docs/USAGE.zh-CN.md` | 使用说明（中文） |
| `docs/USAGE.en.md` | 使用说明（English） |
| `docs/CODE_NOTES.zh-CN.md` | 代码说明：原理、类与方法、处理流程、编译、修改指引 |
| `examples/` | 合成样例（`inlineStr` 原始 / 工具转换后），说明见 `examples/README.md` |
| `CHANGELOG.md` | 变更记录 |

## 编译

```
powershell -ExecutionPolicy Bypass -File build.ps1
```

或双击 `build.bat`。脚本会找到 `%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\csc.exe`，编译两个源码到 `dist\`。

手动编译（中文界面）：

```
csc /target:winexe /out:ExcelFastFix.exe ^
    /r:System.Windows.Forms.dll /r:System.Drawing.dll ^
    /r:System.IO.Compression.dll /r:System.IO.Compression.FileSystem.dll ^
    /r:System.Xml.dll /r:System.Xml.Linq.dll ^
    src\ExcelFastFix.cs src\XlsxFixCore.cs
```

## 验证

用「多语言分隔文本」过滤器导入转换后的文件：有字数即修复成功；还是 0 说明还有其它原因（编码、隐藏表、合并单元格等）。
`examples/` 里有现成的合成对照样例（详见 `examples/README.md`）。

## 已知限制

- 超过 120 MB 的文件跳过（整份 XML 读进内存）
- 老版 `.xls` / `.xlsb`（二进制）不处理，会明确提示失败
- 加密 / 受密码保护的 xlsx 会失败
- 富文本多段（`<r>`）会被合并成纯文本，局部格式丢失（不影响翻译）
- 删行上移（`--trim-top-empty` / `--skip-top-rows`）按 Excel 实际行号上移，仅同步更新行号、单元格坐标、`dimension`、`mergeCells`、`autoFilter`；不含公式引用、定义名称、条件格式、数据验证、超链接、表格对象（Table）的自动重算，建议仅用于纯待翻译源表
- 取消合并填值（`--unmerge`）若合并格左上角含公式，只复制缓存值 `<v>` 不复制公式 `<f>`，避免相对引用错位

## 许可

[MIT](LICENSE)
