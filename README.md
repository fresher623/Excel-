# Excel 合并助手

把多份**同格式**的 Excel 或 CSV 文件按列名对齐，按文件顺序合并成一张标准表，导出为 `.xlsx`。Windows 发行版可离线使用，无需安装 Python 或 Office。

## 下载 v1.12.0

| Windows 版本 | 使用方法 |
| --- | --- |
| [安装版（推荐）](https://github.com/fresher623/Excel-/releases/download/v1.12.0/ExcelMerger-v1.12.0-Windows-Setup.exe) | 运行安装程序，安装后从开始菜单打开「Excel 合并助手」 |
| [免安装版](https://github.com/fresher623/Excel-/releases/download/v1.12.0/ExcelMerger-v1.12.0-Windows-Portable.zip) | 完整解压 ZIP，双击文件夹内的 `Excel合并助手.exe` |
| [命令行版](https://github.com/fresher623/Excel-/releases/download/v1.12.0/ExcelMerger-v1.12.0-Windows-CLI.zip) | 完整解压 ZIP，在程序目录运行 `.\Excel合并助手-命令行.exe --help`，适合批处理和计划任务 |

**v1.12.0** 把「按姓名汇总」升级为可自定义依据列和多列组合的「分组汇总」，并新增「本次清洗完全相同的数据」。查看 [发布说明](https://github.com/fresher623/Excel-/releases/tag/v1.12.0)、[功能与验收范围](docs/需求与改进计划.md) 和 [开发与打包指南](docs/开发与打包指南.md)。

---

## 完全离线

程序在本机读取、预览和导出表格，无需登录或激活，不上传文件。启动时 [`excel_merger/offline.py`](excel_merger/offline.py) 默认拦截 Python 的套接字创建、连接和域名解析。可在源码目录运行离线自检。

```bat
python tests\offline_check.py
```

开发时设置环境变量 `EXCEL_MERGER_ALLOW_NETWORK=1` 会关闭上述拦截。

## 1. 怎么用

1. 打开桌面版。首次试用可选程序目录下 `samples\示例数据` 中的 4 份销售订单。
2. 把文件或文件夹**拖进窗口**，也可以点「添加文件 / 添加文件夹」。
3. 程序先按表头查找历史模板，找不到时尝试自动识别。到「② 格式模板」核对工作表、表头行、列范围和输出列名。
4. 点「预览前 50 行」，对照「③ 原表预览」确认第一条明细和各列都正确。
5. 点「合并并导出」，选择输出位置。如果有跳过的文件或工作表，在「⑤ 运行日志」查看原因。

合并顺序 = 文件列表的顺序，可以用 ↑↓ 调整。

**把同类明细合并成一行**。在窗口顶部勾选「启用分组汇总」，在「汇总依据」里选一列；点「高级汇总设置」可勾选多个依据列，并为每个数据列选择求和、计数、平均值、最大值、最小值、保留首个值或文本合并。依据列和聚合方式随模板保存。勾选「本次清洗完全相同的数据」时，业务列完全相同的明细只留先读到的一条。

**教师工资年度汇总**。添加原版 `.xls` 或 `.xlsx`，在文件列表上方用「选择工作表」切换同批文件共有的工资表。默认选中表四「教师月工资发放花名表」。表一至表三按月度行合并，表五按人员明细合并。选择表四后，程序从首行读取「单位（盖章）」及标题年月，按单位、完整姓名和年份合计工资，一行对应一个人的一个年度。输出列出已计入月份及各月来源。相同单位、姓名和年月的明细一致时只计一次，金额或岗位不一致时会提示来源并暂停导出。可用 `python -m excel_merger.cli -o 汇总.xlsx 一月.xls 二月.xlsx` 在命令行汇总。

## 2. 界面页签

| 页签 | 作用 |
|---|---|
| ① 选择文件 | 添加 / 移除 / 排序，支持拖动文件或文件夹 |
| ② 格式模板 | 定义固定格式：读哪一行做表头、输出哪些列、怎么清洗、输出成什么样 |
| ③ 原表预览 | 切换文件和工作表，查看前 30 行、最多 48 列，拖动框选表头或数据区 |
| ④ 预览结果 | 查看应用模板后的合并样例，无需导出 |
| ⑤ 运行日志 | 每个文件的处理情况、跳过的原因、错误提示 |
| 使用指南 | 首次合并、复用模板、预览和排错说明 |

## 3. "固定格式"就是一份模板

「格式模板」页顶部的「参数说明」解释模板操作、读取、清洗、输出和列定义。各区的「说明」可直接打开对应章节。

程序逐一核对每个文件中选定的工作表，在前 12 行查找表头起点，每张表最多抽取 200 条明细推断列类型。明细条数、左侧空白列和字段顺序可以不同。表头起始行、层数或整组列名不同的文件请分批处理。预览和采样上限不会限制正式导出的行数。

### 设置读取范围

**每张表的明细条数不同时，只框选表头。** 点「原表框选」，拖动选中列名所在的区域，点「设为表头」。回到「格式模板」，把「数据结束行」留空，选择「自动判断」，点「按范围生成」。如果选择「设为数据区」，每张表都会使用相同的起止行列，末行之后的数据会被排除。

| 要做的事 | 在「格式模板」中操作 |
| --- | --- |
| 只读指定工作表 | 选择或输入页签名，再点「自动识别」 |
| 表头超出原表预览范围 | 手动填写表头起止行号和列范围，再点「按范围生成」。单行表头的起止行填同一个数字 |
| 第 3 至 5 行是表头，第 6 行是说明 | 表头起始行填 3，表头结束行填 5，数据起始行填 7 |
| 只读 C 至 G 列 | 起始列填 C，结束列填 G，也可填 3 和 7。点「自动识别」重新查找表头，或点「按范围生成」沿用所填行号。两端都包含 |
| 跳过说明行和备注列 | 点「高级读取」，按原表编号填写跳过行 `8,12,15-20`、跳过列 `D,G,J-M`，再按范围生成 |
| 有隐藏行列或空白表头 | 在「高级读取」中勾选跳过隐藏行或列。取消「跳过空白表头列」可保留无标题列，程序按原列字母命名 |
| 排除表尾签字或合计 | 选「遇到指定文字停止」，在「高级读取」填写 `负责人签字,合计`。读取范围内有单元格以这些文字开头时，该行及后续行不再读取 |

多层表头会生成完整列名，如「收入 / 金额」和「支出 / 金额」。普通别名按完整列名匹配，需要模糊匹配时显式写 `*`。若明细都是文字，请核实第一条明细有没有被当成子标题。可对照 [多行表头样例](samples/多行表头) 和 [5 组样表的操作及预期结果](docs/需求与改进计划.md#样表练习) 试用。

### 保存和复用

重新生成只更新界面。点「保存」更新当前模板，点「另存为」保留旧文件。旧模板没有起止列时默认从 A 列读到最右侧。旧模板的「结束列」若填了 `序号`，新版会沿用「序号中断停止」，可在「高级读取」修改序号列的列名。使用新增读取规则的模板请用 v1.10.0 或更新版本打开。

换一批文件时先点「清空」，再添加新表格。程序会从模板目录和本机已打开或保存的模板记录中查找匹配项。多个模板匹配时可选用其中一份。模板放在外部目录时，可先用「打开」将它加入当前副本的历史记录。

模板是一个普通 JSON 文件，可以保存下来反复用（不同业务存不同模板），也可以直接在记事本里改。
仓库里的 [`templates/示例-订单汇总.json`](templates/示例-订单汇总.json) 就是一份完整例子：

```jsonc
{
  "profileName": "示例：订单汇总模板",
  "source": {              // 怎么读源文件
    "header_row": 1,       // 表头在第几行（上面有标题行就填 2 或 3）
    "header_depth": 1,     // 表头占用的行数
    "data_start_row": null, // 默认从表头下一行开始
    "data_end_row": null,   // row 模式需填写包括在内的最后一行
    "end_mode": "auto",     // auto、row、text、blank、serial、sheet
    "stop_text": "合计,总计,负责人签字",
    "blank_count": 2,
    "stop_column": "",
    "start_column": 1,      // A 列为 1
    "end_column": null,     // 默认读到最右列
    "skip_columns": [],     // 按原表列号填写
    "skip_hidden_rows": false,
    "skip_hidden_columns": false,
    "skip_empty_columns": true,
    "skip_rows": [],       // 要跳过的行号
    "sheets": "all",       // all / ["Sheet1"] / ["*月*"]
    "include_hidden_sheets": false
  },
  "columns": [             // 输出列 = 固定格式的核心
    {
      "field": "订单号",                 // 输出表里的列名
      "match": ["订单编号", "单号", "*订单号*"],  // 源表里叫这些名字都认（支持 * 通配）
      "type": "text",                    // text / number / int / date / datetime / bool
      "required": true                   // 源表没这列就报错，而不是静默出错
    },
    {
      "field": "下单日期",
      "match": ["日期", "下单日期"],
      "type": "date",
      "date_format": "%Y-%m-%d"          // 统一成 2024-03-05
    }
  ],
  "dedupe":   { "enabled": false, "keys": ["订单号"], "keep": "first" },
  "subtotal": { "enabled": false, "patterns": ["合计", "小计"] },
  "dropEmptyRows": true,
  "trimText": true,
  "output": {
    "file_name_template": "订单汇总_{yyyyMMdd_HHmmss}.xlsx",
    "sheet_name": "汇总",
    "add_source_columns": ["来源文件名"],   // 追一列记录数据来自哪个文件
    "freeze_header": true,
    "auto_filter": true,
    "auto_fit_width": true,
    "header_fill": "DCE6F1"
  }
}
```

要点：

- **`match` 是别名列表**，所以各分公司表头叫"订单编号 / 单号 / 订单号"都能对齐到同一列；
- **`type` 决定统一格式**：日期统一成 `2024-03-05`，金额统一成两位小数，被 Excel 存成 `100001.0` 的单号会还原成 `100001`；
- 模板里没匹配上的列会在日志里提示"源表多出的列未合并"，不会静默丢数据。

## 4. 命令行（可选，适合定时任务）

```bat
:: 按样例文件生成一份模板
python -m excel_merger.cli --make-template samples\01_华东分公司_订单明细.xlsx -o templates\新模板.json

:: 从第 5 组样表中只读取 C 至 G 列，跳过第 4 行和 D、E 两列
python -m excel_merger.cli --make-template "samples\表头兼容测试\05_只取C到G列\取C到G列_甲组_3人.xlsx" --start-column C --end-column G --skip-rows 4 --skip-columns D-E -o templates\范围示例.json

:: 按模板合并（可以用 bat 或计划任务定时跑）
python -m excel_merger.cli -t templates\示例-订单汇总.json -o output samples\*.xlsx
```

`--preview 100` 只处理每个文件前 100 行做检查，`--dedupe 订单号` 直接按某列去重。按模板合并时可加 `--group-by 月份,部门` 指定分组依据列、`--agg 金额=平均值` 指定某一列的聚合方式，或用 `--group` 沿用模板保存的配置；`--summarize-names` 是按「姓名」列汇总的旧写法。

## 5. 已知边界

| 情况 | 处理方式 |
|---|---|
| 表头不在第 1 行 | 在「格式模板」里填表头起始行和结束行，再点「按范围生成」 |
| 表下面还有合计、大写金额、签字行 | 若每条明细都有数字序号，在「高级读取」选「序号中断停止」，序号列的列名填 `序号`。若有空序号或字母编号，可改用「遇到指定文字停止」 |
| 一个文件里只有 1 条数据 / 有几十条数据 | 都支持，按行读；多少个文件都能一起合 |
| 各文件表头写法不同 | 在「源表列名 / 别名」里加分号分隔的别名，支持 `*` 通配 |
| 小计 / 合计行夹在数据里 | 选择「读到工作表末尾」，在「数据清洗」勾选「跳过小计行」并核对关键词 |
| 空行、重复订单 | 勾选「删除空行」「跨文件去重」 |
| `.xls` 旧格式 | 支持直接离线读取，包括合并表头和已保存的公式结果 |
| 输出文件正被 Excel 打开 | 自动改名存为 `xxx_1.xlsx`，不覆盖 |
| 单号丢了前导 0（如 `000123` 变成 `123`） | 源数据在 Excel 里就已经丢了，需在源文件把该列设为"文本"格式 |
| 密码保护的工作簿 | 打不开会跳过，并在日志里列出文件名 |

## 6. 构建后的三种发行包

**目标机一律不需要装 Python、不需要装 Office、断网可用。**

| 方式 | 发给对方的文件 | 体验 |
|---|---|---|
| **安装包（推荐）** | `安装包\Excel合并助手-安装程序.exe` | 双击 → 选位置 → 开始安装；自动建**开始菜单 + 桌面快捷方式**，控制面板「应用和功能」里能卸载 |
| 免安装版 | `dist\Excel合并助手-v1.12.0.zip` | 完整解压后运行 |
| 命令行版 | `dist\Excel合并助手-命令行-v1.12.0.zip` | 给批处理/计划任务 |

安装包的行为：

- 默认装到 `%LOCALAPPDATA%\Excel合并助手`，**不需要管理员权限**（也可以选 D 盘等其它位置）
- 桌面快捷方式可勾选；开始菜单快捷方式总会创建
- 控制面板里显示为「Excel 合并助手」，可直接卸载
- 新版卸载按安装清单移除未被修改的发行文件，保留合并结果、个人设置、自定义模板和目录中的其他资料。
- 从 1.0 升级时直接运行新版安装程序。旧版卸载程序会删除整个安装目录。
- 静默安装：`Excel合并助手-安装程序.exe /S [/DIR=路径] [/NOSHORTCUT]`
  静默卸载：`安装目录\uninstall.exe /S`
- 依赖 .NET Framework 4.x（Windows 10/11 自带）；程序没做数字签名，首次运行可能被 SmartScreen 拦，
  点「更多信息 → 仍要运行」

安装包是用 .NET 自带的 C# 编译器做的，**不需要 Inno Setup、不联网**，改完代码重新构建：

```powershell
powershell -ExecutionPolicy Bypass -File installer\build_installer.ps1
```

脚本用 PyInstaller 从源码构建。安装程序写到根目录的 `安装包/`，免安装版和命令行版 ZIP 写到 `dist/`。

## 6.1 重新打 PyInstaller 版本（改代码后）

```bat
python -m pip install -e ".[build]"
pyinstaller --noconfirm --onedir --windowed --name "Excel合并助手" ^
  --icon assets\app.ico --add-data "assets;assets" ^
  --exclude-module numpy --exclude-module lxml --exclude-module PIL ^
  --exclude-module pandas --exclude-module matplotlib main.pyw
```

几个踩过的坑，打包前值得知道：

- **用目录版（`--onedir`），不要单文件（`--onefile`）**：单文件每次启动都要往 `%TEMP%` 解压约 27 MB，
  冷启动慢 2~4 秒，而且不少公司策略禁止从临时目录运行程序，会被拦下；目录版没有这些问题。
- **`--exclude-module` 那几行必须加**：PyInstaller 的 openpyxl 钩子会把 numpy / PIL / lxml 一起拖进来，
  体积从 27 MB 涨到 74 MB，而我们一个都用不到。
- `--add-data` 在 Windows 上用**分号**分隔；`--windowed` 表示不弹黑色控制台窗口。
- 窗口程序没有控制台，`sys.stdout` 是 `None`，所以 `main.pyw` 开头会把输出重定向到
  `%TEMP%\Excel合并助手-错误日志.txt`，真出问题时去那里看完整报错。

## 7. 目录结构

```
excel_merger/          程序本体
  engine.py            合并引擎（读表 → 对齐列 → 清洗 → 写 xlsx），不依赖界面
  profile.py           模板的数据模型与校验
  offline.py           离线保护（封死 socket）
  ui.py                桌面界面（tkinter）
  cli.py               命令行版
main.pyw               界面入口（无控制台）
main_cli.py            命令行版入口（打包用）
启动 Excel 合并助手.bat  双击启动（源码方式）
安装包/                安装程序
dist/                 免安装版、命令行版和历史版本
  Excel合并助手-v1.12.0.zip    免安装版压缩包
installer/             安装程序的 C# 源码 + 构建脚本（不依赖 Inno Setup）
samples/               演示用样例表格
templates/             模板存放处
output/                默认输出目录
scripts/               生成样例 / 生成图标
tests/smoke.py         引擎端到端自测（29 项检查）
tests/offline_check.py 离线能力自检
tests/ui_shots.py      界面自动截图（开发用）
```

## 8. 自测

```bat
set PYTHONUTF8=1
python tests\smoke.py
python tests\offline_check.py
python tests\header_compat_check.py
python tests\range_check.py
python tests\source_selection_ui_check.py
python tests\empty_sheets_check.py
python tests\name_merge_check.py
python tests\batch_options_ui_check.py
python tests\group_summary_check.py
python tests\group_options_ui_check.py
```

`smoke.py` 会生成样例数据、跑完整合并流程，并回读输出文件校验表头样式、冻结窗格、日期/金额格式。

## 开源许可

本项目采用 [MIT 许可证](LICENSE)。版权署名为 fresher623。
