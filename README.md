# Excel 合并助手

从 [需求与改进计划](docs/需求与改进计划.md) 查看需求、实现与验收记录。测试脚本在 `tests/`，演示和测试样表在 `samples/`，构建后的安装程序在根目录的 `安装包/`。

开发环境、测试和打包步骤见 [开发与打包指南](docs/开发与打包指南.md)。Python 版本要求和依赖统一记录在 [pyproject.toml](pyproject.toml)。

把多份**同格式**的 Excel / CSV 表格，按一套自己定义的"固定格式"，合并成一张标准表。
Windows 桌面小工具，纯 Python 标准库 + openpyxl + xlrd 实现，**不需要安装 Office，也不需要联网**。

---

## 完全离线

这不是"碰巧没联网"，而是**从代码到运行时都封死**：

| 层面 | 保证 |
|---|---|
| 依赖 | 只用 Python 标准库 + `openpyxl` + `xlrd`，没有任何联网库；源码里连 `urllib` / `requests` 都不存在 |
| 运行时 | 启动时 [`excel_merger/offline.py`](excel_merger/offline.py) 会把 `socket` 的创建连接、DNS 解析全部替换成抛异常，**任何联网尝试都会立刻失败并报"离线版"** |
| 数据 | 文件只在本机读写，不写注册表、不上传、无埋点、无自动更新、无激活校验 |
| 目标机 | 打出 exe 后，对方**不需要装 Python、不需要装 Office、断网可用** |

自检脚本会验证这一点：

```bat
python tests\offline_check.py
:: 4/4 个联网入口被拦截，且没有任何联网库被加载
```

万一以后需要临时放开（比如做云盘同步），设 `set EXCEL_MERGER_ALLOW_NETWORK=1` 即可，默认永远关闭。

## 1. 怎么用

1. 双击 **`启动 Excel 合并助手.bat`**（不弹黑色控制台窗口）
2. 把 Excel 文件或整个文件夹**拖进窗口**，也可以点「添加文件 / 添加文件夹」
3. 添加新批次时先按表头查找历史模板。找不到时尝试生成，也可以点「按文件生成」查看并确认表头
4. 到「② 格式模板」核对列名 → 点右上角「预览前 50 行」看看结果
5. 点「合并并导出」，选个输出文件夹，完成

合并顺序 = 文件列表的顺序，可以用 ↑↓ 调整。

**教师工资年度汇总**。添加原版 `.xls` 或 `.xlsx`，在文件列表上方用「选择工作表」切换同批文件共有的工资表。默认选中表四「教师月工资发放花名表」。表一至表三按月度行合并，表五按人员明细合并。选择表四后，程序从首行读取「单位（盖章）」及标题年月，按单位、完整姓名和年份合计工资，一行对应一个人的一个年度。输出列出已计入月份及各月来源。相同单位、姓名和年月的明细一致时只计一次，金额或岗位不一致时会提示来源并暂停导出。可用 `python -m excel_merger.cli -o 汇总.xlsx 一月.xls 二月.xlsx` 在命令行汇总。

## 2. 界面页签

| 页签 | 作用 |
|---|---|
| ① 选择文件 | 添加 / 移除 / 排序，支持拖动文件或文件夹 |
| ② 格式模板 | 定义固定格式：读哪一行做表头、输出哪些列、怎么清洗、输出成什么样 |
| ③ 原表预览 | 按需在后台查看一个源文件的一张工作表，最多显示前 30 行、48 列，可切换文件和页签 |
| ④ 预览结果 | 查看应用模板后的合并样例，无需导出 |
| ⑤ 运行日志 | 每个文件的处理情况、跳过的原因、错误提示 |
| 使用指南 | 首次合并、复用模板、预览和排错说明 |

## 3. "固定格式"就是一份模板

「格式模板」页顶部的「参数说明」解释模板操作、读取、清洗、输出和列定义。各区的「说明」可直接打开对应章节。

可先添加两份或更多数据量不同的同格式样表，再点「② 格式模板 → 按文件生成」。程序比较样表前 12 行的共同表头，每份样表最多抽取 200 条来推断列类型。确认建议的表头、检查列类型和结束列，保存模板后即可添加同格式文件批量处理。表头位置或列结构不一致时，先按格式分组。正式导出会读取全部有效数据。

可在 [多行表头样例](samples/多行表头) 中试用两层 Excel 表头和三层 CSV 表头。多行表头可以在「按文件生成」里输入连续范围，例如 `3-5`。Excel 按实际合并区域组合父标题和子列名；CSV 中上层标题的空格位沿用左侧标题。程序会为常见分组表头建议范围。生成模板会核对所有选中的工作表。普通别名按完整表头匹配，需要模糊匹配时显式写 `*`。

换一批文件时先点「清空」，再添加新表格。程序会从模板目录和本机已打开或保存的模板记录中查找匹配项。多个模板匹配时可选用其中一份。模板放在外部目录时，可先用「打开」将它加入当前副本的历史记录。

模板是一个普通 JSON 文件，可以保存下来反复用（不同业务存不同模板），也可以直接在记事本里改。
仓库里的 [`templates/示例-订单汇总.json`](templates/示例-订单汇总.json) 就是一份完整例子：

```jsonc
{
  "profileName": "示例：订单汇总模板",
  "source": {              // 怎么读源文件
    "header_row": 1,       // 表头在第几行（上面有标题行就填 2 或 3）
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

:: 按模板合并（可以用 bat 或计划任务定时跑）
python -m excel_merger.cli -t templates\示例-订单汇总.json -o output samples\*.xlsx
```

`--preview 100` 只处理每个文件前 100 行做检查，`--dedupe 订单号` 直接按某列去重。

## 5. 已知边界

| 情况 | 处理方式 |
|---|---|
| 表头不在第 1 行 | 模板里把「表头行」改成 2 / 3 |
| 表下面还有合计、大写金额、签字行 | 「结束列」填 `序号`：这一列一旦不是数字就停止读取，自动跳过下面那些行 |
| 一个文件里只有 1 条数据 / 有几十条数据 | 都支持，按行读；多少个文件都能一起合 |
| 各文件表头写法不同 | 在「源表列名 / 别名」里加分号分隔的别名，支持 `*` 通配 |
| 小计 / 合计行夹在数据里 | 勾选「跳过小计行」 |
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
| 免安装版 | `dist\Excel合并助手-v1.8.0.zip` | 解压即用，不写注册表，删文件夹=卸载 |
| 命令行版 | `dist\Excel合并助手-命令行-v1.8.0.zip` | 给批处理/计划任务 |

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
  Excel合并助手-v1.8.0.zip     免安装版压缩包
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
python tests\smoke.py          :: 29 项：合并、类型转换、去重、样式、模板往返
python tests\offline_check.py  :: 4/4 联网入口被拦截
```

`smoke.py` 会生成样例数据、跑完整合并流程，并回读输出文件校验表头样式、冻结窗格、日期/金额格式。

## 开源许可

本项目采用 [MIT 许可证](LICENSE)。版权署名为 fresher623。
