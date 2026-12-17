# ExcelFastFix 代码说明

> 对应代码：`main`（2026-12-17 合并 PR #1 后）
> 最后更新：2026-12-17

## 一、背景：为什么要有这个工具

XLSX 单元格里的文字有三种存法：

| 存法 | 标记 | 文字位置 |
|---|---|---|
| 共享字符串 | `t="s"` | `xl/sharedStrings.xml` 里，单元格存索引 |
| 公式结果 | `t="str"` | 单元格内 |
| 内联字符串 | `t="inlineStr"` | 单元格的 `<is>` 里 |

memoQ 的 **多语言分隔文本（Multilingual Delimited Text）过滤器**只处理前两种，**不支持 `inlineStr`**。
结果：用该过滤器导入这类 xlsx 时，单元格是空的，字数为 0；部分文件导出也会失败。

- 飞书 / Lark 导出的 xlsx 用的就是 `inlineStr`，并且没有 `sharedStrings.xml`；
- 同一个文件用「Microsoft Excel」过滤器能读；在 Excel 里打开→另存→关闭（会改写成共享字符串）后也能读。

本工具在 memoQ 之外把这类文件里的 `inlineStr` 转成共享字符串，之后即可用「多语言分隔文本」过滤器导入。

## 二、仓库结构

| 路径 | 说明 |
|---|---|
| `src/XlsxFixCore.cs` | 共享 XML 核心：`ConvertOptions`、`ConvertStats`、`XlsxFix`（转换 + 可选预处理）、`CliRunner`（命令行入口）；使用 `System.Xml.Linq` |
| `src/ExcelFastFix.cs` | 中文界面（WinForms）；带参数运行时走命令行，不带参数时启动图形界面 |
| `src/ExcelFastFix_EN.cs` | 英文界面；除界面文字/字体外与中文版一致 |
| `cli/excel_fast_fix.py` | 跨平台 Python 3 命令行（零第三方依赖；macOS / Linux / Windows） |
| `mac/ExcelFastFix.command` | macOS 双击启动脚本（`osascript` 原生对话框 → 调 Python CLI） |
| `tests/test_excel_fast_fix.py` | 回归测试（7 个用例；Windows 上同时测 Python CLI 和 exe） |
| `dist/ExcelFastFix.exe` | 中文界面成品（约 46 KB） |
| `dist/ExcelFastFix_EN.exe` | 英文界面成品（约 47 KB） |
| `dist/ExcelFastFix-macOS-2.7.zip` | macOS 打包（`cli/` + `mac/` + 样例 + `README-macOS.md`；需要 Python 3） |
| `build.ps1` / `build.bat` | 编译脚本（.NET Framework 4.x `csc`） |
| `docs/` | 使用说明、代码说明、界面截图 |
| `examples/` | 合成样例（`inlineStr` 原始 / 转换后） |

**总体数据流：**

```
GUI / CLI  →  XlsxFix.Convert(inPath, outPath, options, msg)  →  xlsx（改写后的 zip）
                    │
                    ├─ 读 zip → [Content_Types].xml 校验
                    ├─ 读现有 sharedStrings
                    ├─ 逐张 sheet：inlineStr 转换 → 可选取消合并填值 → 可选删顶部行
                    ├─ 重建 sharedStrings（如需要）
                    └─ 写 zip（保持原始条目顺序）
```

## 三、核心转换 `XlsxFix.Convert`

### 入口与限制

- `IsSupportedOpenXml(path)`：`.xlsx` / `.xlsm`；
- `IsLegacyBinaryExcel(path)`：`.xls` / `.xlsb` → 明确报错，不处理；
- 文件超过 120 MB 直接返回失败，`msg = "超过 120 MB，已跳过"`；
- 读 zip 失败（损坏 / 加密）→ 返回失败并带异常信息；
- 缺 `[Content_Types].xml` → 视为无效 xlsx。

### 步骤

1. **读入全部 zip 条目**到 `Dictionary<string, byte[]>`（大小写不敏感），同时记录原始顺序 `order`
   和实际条目名 `actualNames`；
2. **读现有 `xl/sharedStrings.xml`**（按实际条目名大小写不敏感查找）：
   - 用 `XDocument` 解析；
   - 逐个记录 `<si>`，`siList` 保存克隆；
   - 用所有 `<t>` 文本拼出的纯文本建立 `plainIndex`（文本 → 索引），供去重；
   - 命名空间取根元素命名空间（默认 `NS_MAIN`）；
3. **逐张工作表**：匹配 `^xl/worksheets/[^/]+\.xml$`（不区分大小写，支持非常规表名和带前缀的 XML）；
   - 1) `ConvertInlineStrings`：`inlineStr` → 共享字符串；
   - 2) `options.UnmergeFill` → `UnmergeAndFill`；
   - 3) `options.SkipTopRows > 0 || options.TrimTopEmptyRows` → `RemoveTopRows`；
   - 统计该表 `t="s"` 引用数，累加到 `totalSharedRefs`；
   - 有改动则把 XML 写回该条目；
4. **无任何改动**（`!stats.Modified`）：源、输出不同则原样复制，`msg = "无需转换，已复制"`；
5. **重建 `sharedStrings.xml`**（仅当本次转换了 inlineStr）：
   ```xml
   <sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
        count="totalSharedRefs" uniqueCount="siList.Count">
     …原有及新增的 <si>…
   </sst>
   ```
   - `count` 是整本工作簿里 `t="s"` 单元格的总数；
   - `uniqueCount` 是 `<si>` 条目总数（包含原有条目）；
   - `EnsureContentType`：补 `[Content_Types].xml` 的 `/xl/sharedStrings.xml` Override；
   - `EnsureWorkbookRelationship`：补 `xl/_rels/workbook.xml.rels` 的 sharedStrings Relationship，
     Id 冲突时用 `rIdSharedStrings`/`rIdSharedStrings2`…
6. **写输出**：`ZipArchiveMode.Create`，按原 `order` 写条目（新增 sharedStrings 追加到末尾），
   `CompressionLevel.Optimal`；原条目内容（未改动的 XML）原样保留。

### inlineStr 转换细节

- 用 `XDocument` + `LocalName` 判断 `sheetData` / `row` / `c` / `is` / `t`，**不依赖前缀写法**；
- 只处理 `t="inlineStr"` 的单元格；
- 文本 = `<is>` 内所有 `<t>` 后代内容拼接（没有 `<t>` 时回退取元素文本）；
- 去重：文本相同复用已有索引（含原 sharedStrings 里已有的文本）；
- 新建条目写成 `<si><t xml:space="preserve">文本</t></si>`；
- 重写单元格：`t="s"`，删掉 `<is>`、`<v>`，追加 `<v>索引</v>`，**保留其它属性**（如 `r`、`s`）；
- 富文本多段 `<r>` 会被合并为纯文本（局部格式丢失）。

### 可选预处理 1：`UnmergeAndFill`（取消合并并填值）

- 读取 `<mergeCells>` 下所有 `<mergeCell ref="…">`；
- 对每个合并区域：
  - 解析 `A5:A6` / `B5:C5` 这类范围；
  - 取左上角单元格；若其 `<v>` 非空或存在 `<is>` 才填值；
  - 范围内其它单元格：复制 `t` 属性；目标没有 `s` 时才复制左上角 `s`；
    删掉目标原有的 `<v>` / `<is>` / `<f>`，再复制左上角的 `<v>` 或 `<is>`；
  - 必要时创建缺失的 `<row>` / `<c>`（按行号、列号插入正确位置）；
  - 左上角是公式时**不复制 `<f>`**，只复制缓存值 `<v>`（避免相对引用错位）；
- 最后删除整个 `<mergeCells>` 元素。

### 可选预处理 2：`RemoveTopRows`（删除顶部行）

- 收集 `<row>` 列表及其行号（缺 `r` 时按顺序递推）；
- `cut = SkipTopRows`（默认 0）；
- 勾选 `TrimTopEmptyRows` 时：从行号 > cut 的行里找第一个非空行，
  `rowsToRemove = 该行行号 - 1`（找不到则 `rowsToRemove = cut`）；
- 否则 `rowsToRemove = cut`；
- 删除行号 `<= rowsToRemove` 的行；其余行：
  - `<row r>` 减 `rowsToRemove`；
  - 每个 `<c r>` 的行号减 `rowsToRemove`；
- 同步更新：
  - `<dimension ref>`（整体下移，下限夹到 1）；
  - `<mergeCells>`（完全落在删除范围内的合并区域删除；跨界的上移，`count` 更新）；
  - `<autoFilter ref>`（同理）；
- 返回删除/上移的行数。

**注意：`--skip-top-rows N` 按 Excel 行号处理**——例如表格 XML 从第 4 行开始（前面行被省略），
`--skip-top-rows 2` 会把第 4 行上移到第 2 行（回归测试第 6 项就是这个预期行为）。

**不更新**：公式引用、定义名称、条件格式、数据验证、超链接、Excel 表格对象（Table）等——
因此预处理只建议用在纯待翻译源表上。

### 单元格空值判断 `IsRowEmpty`

- `t="s"`：取 `<v>` 索引，查 `siPlainTexts`（包含原有及本次新增的共享字符串）是否非空白；
- `t="inlineStr"`：取 `<is>` 文本是否非空白；
- 其它：`<f>` 公式文本或 `<v>` 值非空白 → 非空；
- 其它单元格属性/空白字符忽略。

### 其它辅助

| 方法 | 说明 |
|---|---|
| `ExtractSiPlainText(siEl)` | 拼接 `<si>` 内所有 `<t>` 的文本（用于去重 / 空行判断） |
| `ExtractCellInlineText(cell)` | 拼接 `<is>`（或单元格本身）内所有 `<t>` 的文本 |
| `FindChild` / `FindCellInRow` / `GetOrCreateRow` / `GetOrCreateCell` | XML 查找与按序插入 |
| `ParseCellRef` / `ParseRange` / `ShiftRangeRef` / `ColToLetters` | 单元格地址、范围解析与行号上移 |
| `CountSharedStringRefs` | 统计一张表里 `t="s"` 单元格数量 |
| `LoadXml` / `SaveXml` | `XDocument` 读写（保留空白；UTF-8 无 BOM） |
| `EnsureContentType` / `EnsureWorkbookRelationship` | 补 `[Content_Types].xml` / workbook rels |

## 四、命令行入口 `CliRunner`

`Main(args)`：`args.Length > 0` → `CliRunner.Run(args, english)`；否则启动 WinForms。

参数（C# 与 Python 版一致）：

| 参数 | 说明 |
|---|---|
| `-i` / `--in` / `--input` | 输入文件或目录（可重复）；也接受位置参数 |
| `-o` / `--out` / `--output` | 输出：单个输入且以 `.xlsx`/`.xlsm` 结尾时按文件；否则按目录 |
| `--unmerge` | 取消合并并填值 |
| `--trim-top-empty` | 删除顶部连续空白行 |
| `--skip-top-rows N` | 删除顶部前 N 行（N ≥ 0） |
| `--memoq-clean` | 等价于 `--unmerge --trim-top-empty` |
| `--overwrite` | 覆盖已存在的输出文件 |
| `--flat` | 不保留子文件夹结构 |
| `-h` / `--help` | 帮助（C# 还支持 `/?`） |

行为：

- 单个文件输入 + 输出扩展名为 `.xlsx`/`.xlsm` → 输出为文件；否则按目录处理；
- 源 = 输出时跳过；输出已存在且无 `--overwrite` 时跳过；
- 目录输入递归收集 `.xlsx/.xlsm/.xls/.xlsb`，跳过输出目录本身；
- `.xls`/`.xlsb` 在转换时返回失败（退出码 1，并输出提示）；
- 退出码：0 成功、1 有失败/输入不存在、2 参数错误；
- Windows exe 是 `winexe`，CLI 用 `AttachConsole(ATTACH_PARENT_PROCESS)` 接上父进程控制台；
- 结束打印成功/失败/跳过统计。

## 五、Python CLI（`cli/excel_fast_fix.py`）与 macOS

- 只依赖 Python 3 标准库（`zipfile`、`xml.etree.ElementTree`、`argparse` 等）；
- 参数与 C# 版一致（`--in` 可重复，也接受位置参数；`-o/--out` 必填）；
- 逻辑为 C# 版的镜像：同样的 inlineStr 转换、取消合并填值、删顶部行、输出文件判断、跳过规则；
- **命名空间保留**：解析时用 `ET.iterparse(..., events=("start-ns",))` 收集原前缀声明，
  序列化前 `ET.register_namespace` 重新注册，并在根标签上补回 ElementTree 省略的 `xmlns:*` 声明——
  否则 `mc:Ignorable="x14ac xr xr2 xr3"` 这类引用会失效，导致 Excel 打不开（回归测试第 2 项）；
- 已知差异/限制：修改后的 XML 由 ElementTree 重新写出，原文件中的 XML 注释/处理指令可能丢失（不影响 Excel 打开）；
  富文本合并、删行限制等与 C# 版相同。

**macOS 启动脚本 `mac/ExcelFastFix.command`：**

- `osascript` 弹窗选文件/文件夹、输出、可选预处理项、跳过行数；
- 单文件时用「另存为」对话框，默认文件名 `<原名>_fixed.<扩展名>`；
- 多文件 / 文件夹时选输出目录；
- 最后调用 `python3 cli/excel_fast_fix.py`；
- 依赖本机 Python 3（无第三方库）；首次运行可能需右键 → 打开（Gatekeeper）；
- **未做 macOS 实机自动化测试**（回归测试只覆盖 Python CLI 与 Windows exe）。

## 六、界面与交互（MainForm）

- 选择：拖放 / 现代文件夹对话框 / 文件多选（过滤 `.xlsx;.xlsm;.xls;.xlsb`）；
  `CollectFiles` 递归收集并跳过输出目录；
- 新增控件（默认关闭）：
  - `chkUnmerge`「取消合并单元格并填充值」；
  - `chkTrimTopEmpty`「删除顶部空白行（使标题行置顶）」；
  - `numSkipTopRows`「跳过顶部前 N 行」（0–100）；
- `StartWork()` 把勾选状态装进 `ConvertOptions`（`UnmergeFill` / `TrimTopEmptyRows` / `SkipTopRows`），
  交给后台线程 `Run(src, dst, files, opts)`；每个文件调用
  `XlsxFix.Convert(f, outPath, opts, out msg)`；
- 进度条、日志、统计逻辑与旧版一致；源文件不改；输出已存在默认跳过。

## 七、编译与依赖

- 目标：**.NET Framework 4.x**，`csc`（`%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\csc.exe`）；
- 引用：`System.dll`、`System.Windows.Forms.dll`、`System.Drawing.dll`、
  `System.IO.Compression.dll`、`System.IO.Compression.FileSystem.dll`、
  `System.Xml.dll`、`System.Xml.Linq.dll`；
- 目标类型 `winexe`，`anycpu`，`/optimize+`；无 NuGet 依赖；
- 每次编译：界面源码 + `src\XlsxFixCore.cs`：

```
powershell -ExecutionPolicy Bypass -File build.ps1
```

（等价 csc 命令见根目录 `README.md`。）

## 八、验证 / 测试

**回归测试（仓库内）：**

```
python3 tests/test_excel_fast_fix.py
```

7 个用例（Python CLI；Windows 上同时测两个 exe）：

1. 基线样例 `examples/sample_inlinestr.xlsx`（18 单元格 → 16 条共享字符串，`count=18`）；
2. Excel 16 生成的 `mc:Ignorable` + 未引用的命名空间声明（不得出现 `ns1/ns2/ns3` 改名）；
3. 带命名空间前缀的标签（`<x:c>`/`<x:t>`）+ 大写自定义 sheet 名 + 精确 `count`；
4. `--memoq-clean`（取消合并 1 处、填充 + 删除 3 个顶部空行、`dimension` 上移）；
5. `--skip-top-rows 1 --trim-top-empty`（标题行 + 空行后表头到第 1 行）；
6. `--skip-top-rows 2` 对省略前导行（按 Excel 行号上移，第 4 行 → 第 2 行）；
7. `.xls` 明确报错。

**历史实测：**

- 合成样例：原始 18 个 `inlineStr`、无 sharedStrings → 转换后 18 个 `t="s"`、16 条 `<si>`；
- 早期飞书导出真实样例（未随仓库提供）：787 个 `inlineStr` → 787 个 `t="s"`、227 条 `<si>`，
  内容逐格比对 0 差异；
- 大文件：23 MB / 1,372,748 单元格约 13.2 秒，内存增量约 314 MB（旧版数据）；
- 转换后的文件用 memoQ「多语言分隔文本」过滤器导入，有正常字数即修复成功。

## 九、已知限制

| 项 | 说明 |
|---|---|
| 120 MB 上限 | 整份 XML 读进内存；超过跳过 |
| `.xls` / `.xlsb` | 老版二进制格式，直接报错，需要 Excel 另存为 `.xlsx` |
| 加密文件 | 受密码保护的 xlsx 读不了，会失败 |
| 富文本 | `<r>` 多段会合并为纯文本，局部格式丢失（对翻译无影响） |
| 删行移位 | 只同步行号、单元格坐标、`dimension`、`mergeCells`、`autoFilter`；公式引用、定义名称、条件格式、数据验证、超链接、表格对象（Table）不重算 |
| 取消合并 | 左上角是公式时只复制缓存值 `<v>`，不复制 `<f>` |
| 停止按钮 | 源码保留 `stopping` 字段，但界面没有停止按钮 |
| Python 版 | ElementTree 重写后可能丢失 XML 注释/处理指令（不影响 Excel）；macOS 启动脚本未做实机自动化测试 |
| 其他 | 源文件不改；输出已存在默认跳过；只改结构，不改文字内容 |

## 十、修改指引

- **改界面文案**：中文、英文是两个源码文件，界面字符串直接写死；
- **加/减支持的文件类型**：`XlsxFix.IsSupportedOpenXml`（同时改 Python `is_supported_openxml`）；
- **改转换行为**：改 `src/XlsxFixCore.cs` 的 `ConvertInlineStrings` / `UnmergeAndFill` /
  `RemoveTopRows`，并同步 `cli/excel_fast_fix.py` 的对应函数；
- **改命令行参数**：C# 改 `CliRunner.Run` 与 `PrintHelp`，Python 改 `build_parser` / `main`；
- **改 macOS 交互**：`mac/ExcelFastFix.command`；
- 改完跑 `build.ps1`，并运行 `tests/test_excel_fast_fix.py` 回归；
  新增 XML 边界场景（例如命名空间、合并、删行）时请同时加测试用例。

## 十一、版本记录

| 日期 | 版本 | 变更 |
|---|---|---|
| 2026-12-09 | v2.6 | 中文界面版：直接改写 xlsx 结构（4 ms/文件），不依赖 Excel |
| 2026-12-17 | v2.6-EN | 增加英文界面版 `ExcelFastFix_EN.exe`；代码入库（本目录） |
| 2026-12-17 | main（PR #1） | 抽出 `XlsxFixCore.cs`；新增 CLI 模式、可选预处理（取消合并填值 / 删顶部空白行 / 跳过前 N 行）；Python 3 CLI（macOS/Linux/Windows）；macOS 双击脚本；7 个回归测试；修复非常规表名、命名空间前缀、`count`/`rId` 冲突等边界 |
