<div align="center">

# HNU 课表 → WakeUp CSV

将“学生个人课表” (.xls / .xlsx) 转为 WakeUp 可导入的 CSV（可选导出审阅用 .xlsx）。

简单 · 本地 · 无需修改源文件

</div>

## 目录
- [特性](#特性)
- [安装](#安装)
- [快速开始](#快速开始)
- [使用方式](#使用方式)
- [命令行参数](#命令行参数)
- [输出格式](#输出格式)
- [FAQ](#faq)
- [示例输出](#示例输出)
- [可选打包](#可选打包)
- [贡献 & 高级文档](#贡献--高级文档)
- [上传前检查](#上传前检查)
- [许可证](#许可证)

## 特性
- 支持 .xls / .xlsx
- 复杂周次：区间 / 离散 / 单双周混合
- 节次解析避免时间串误判（防 1-9 泛滥）
- 地点多级提取（关键字 / 括号 / 方括号 / 兜底）
- 周次整体偏移（处理“第0周”）
- 过滤无地点行：`--skip-no-location`
- 四种使用方式：CLI / Web / GUI / 拖拽
- 输出列完全符合 WakeUp 模板

## 安装
Python ≥ 3.8
```powershell
pip install xlrd openpyxl
```
（Web/GUI 也用：`pip install -r requirements.txt`）

## 快速开始
```powershell
python hnu_timetable_converter.py 学生个人课表_你的学号.xls -o wakeup.csv
```
WakeUp：课程表 → 导入课表 → 从文件导入 → 选 `wakeup.csv`

审阅用 Excel：
```powershell
python hnu_timetable_converter.py 学生个人课表_你的学号.xls -o wakeup.csv --excel-output wakeup.xlsx
```

## 命令行参数
| 参数 | 说明 | 默认 |
|------|------|------|
| input | 课表 .xls/.xlsx 文件 | 必填 |
| -o / --output | 输出 CSV 文件名 | wakeup_schedule.csv |
| --excel-output | 额外输出 Excel | 无 |
| --header-scan-max | 星期行最大扫描行数 | 15 |
| --week-offset | 全部周次整体偏移 | 1 |
| --skip-no-location | 过滤地点=无 的行 | 关闭 |

## 输出格式
列：`课程名称,星期,开始节数,结束节数,老师,地点,周数`

> WakeUp 导入模板本身不包含“具体上课时间(08:00~09:40)”这一列，只使用“开始节数/结束节数”让 App 在其内部时间表（节次->时间映射）中渲染。若你需要在导出的 CSV 里看到具体时刻，需要额外扩展列（可后续加一个 `--with-time` 选项把节次映射到固定时间写出）。

## FAQ
**空输出？** 可能没找到星期行：调大 `--header-scan-max`。

**出现第0周？** 默认 `--week-offset 1` 会把 `0-3` → `1-4`。

**想过滤备注行？** 加 `--skip-no-location`。

**.xlsx 报需要 openpyxl？** 安装：`pip install openpyxl`。

更多细节：`docs/ADVANCED.md`。

## 使用方式
| 场景 | 方式 | 命令 |
|------|------|------|
| 命令行 | 直接转换 | `python hnu_timetable_converter.py 课表.xls -o wakeup.csv` |
| Web | 预览前 30 行 | `python web_app.py` 打开 http://127.0.0.1:5000 |
| GUI | 桌面窗口 | `python gui_app.py` |
| 拖拽 | 快速生成 | 将课表拖到 `drag_convert.bat` |

## 示例输出
```
课程名称,星期,开始节数,结束节数,老师,地点,周数
高等数学AⅠ,2,1,2,朱郁森,综合教学楼(综102),1-3、6-17
```

## 可选打包
```powershell
pip install pyinstaller
pyinstaller --noconsole --clean --add-data "hnu_timetable_converter.py;." gui_app.py -n HNU2WakeUp_GUI
```
命令行版：
```powershell
pyinstaller --clean --add-data "hnu_timetable_converter.py;." hnu_timetable_converter.py -n hnu_cli
```

## 贡献 & 高级文档
解析/节次/地点细节：`docs/ADVANCED.md`

欢迎提供无法解析的课表示例（可打码）。

潜在后续：节次合并 / iCal 导出 / 过滤规则。

## 上传前检查
1. 去除隐私文件（勿提交真实课表）。
2. `.gitignore` 生效（忽略 outputs/ & 打包产物）。
3. 有 `LICENSE` (MIT)。
4. README 精简且可读。
5. （可选）添加截图或示例 CSV。
6. （可选）打 tag：`git tag v0.1.0`。

## Web / GUI / 拖拽
Web：`python web_app.py` → 浏览器访问 http://127.0.0.1:5000 预览前 30 行。

GUI：`python gui_app.py` 选择文件 → 设置可选参数 → 转换。

拖拽：把课表文件拖到 `drag_convert.bat`，自动在 outputs/ 生成 CSV 并高亮。

输出目录：CLI => 当前目录；Web/GUI/拖拽 => `outputs/`。

停止 Web：在终端 Ctrl + C。

自动清理：Web 模式会定期清除过期 CSV（见代码常量）。

## 许可证
MIT License，见 `LICENSE`。

---

Made for quick personal schedule importing.

## 三种使用方式对比
| 方式 | 适合人群 | 是否需手动安装依赖 | 可视化预览 | 是否多文件列表 | 额外说明 |
|------|----------|------------------|------------|----------------|----------|
| 命令行 `python hnu_timetable_converter.py` | 熟悉终端 | 需要 | 否 | 否 | 最灵活，可组合参数 |
| 浏览器 Web (`web_app.py` / `start_web.bat`) | 想要预览 | 首次自动安装 | 是 (30 行) | 否 | 自动清理过期 CSV |
| 桌面 GUI (`gui_app.py`) | 不会命令行 | 手动安装一次 | 否 | 是 | 双击运行、低门槛 |
| 拖拽批处理 (`drag_convert.bat`) | 超级懒/批量 | 首次自动安装 | 否 | 否 | 直接产出 CSV 并定位 |

选择建议：
- 追求最少步骤：拖拽批处理
- 需要确认解析是否正确：Web 预览
- 想批量查看历史结果：GUI
- 需要脚本化 / 后续自动化：命令行


## 反馈
若有无法解析的课表样式、字段缺失、导入失败等情况，可提供：
1. 截图（隐去敏感信息）
2. 原始 `.xls` 样例（可裁剪）
3. 期望输出差异描述

欢迎继续提出需求，我会协助改进。

## PyInstaller 打包成可执行文件（可选）
如果希望给完全没有 Python 环境的同学使用，可打包为独立 exe。

### 1. 安装 PyInstaller
```powershell
pip install pyinstaller
```

### 2. 推荐两种打包方式
#### (a) 仅图形界面 (推荐给普通同学)
打包 `gui_app.py`：
```powershell
pyinstaller --noconsole --clean --add-data "hnu_timetable_converter.py;." gui_app.py -n HNU2WakeUp_GUI
```
说明：
- `--noconsole` 隐藏黑色终端窗口
- `--add-data` 确保核心脚本被包含（Windows 下分号分隔；Linux/macOS 用冒号）
- 生成目录：`dist/HNU2WakeUp_GUI/`

#### (b) 同时包含命令行工具
```powershell
pyinstaller --clean --add-data "hnu_timetable_converter.py;." hnu_timetable_converter.py -n hnu_cli
```
可再单独为 GUI 打一次：(如上方式 a)

### 3. 产物分发
分发时只需打包目录整个压缩发送（不要只发 exe，目录里有依赖 DLL）。

### 4. 常见打包问题
| 问题 | 现象 | 解决 |
|------|------|------|
| 中文路径/空格导致失败 | 报编码或找不到文件 | 在无空格/纯英文路径下打包，如 `C:\build` |
| 双击 exe 无界面 | 进程瞬间退出 | 先用不加 `--noconsole` 观察报错，再修复依赖 |
| 打包后解析 .xlsx 报错 | 缺 openpyxl | 打包前确保已 `pip install openpyxl`（已会被收集） |
| 体积过大 | 目录几十 MB | PyInstaller 属静态打包，属正常；可用 UPX 再压缩（可选） |
| 杀毒误报 | 被隔离 | 让用户从可信渠道获取；加签名可降低风险 |

### 5. 降体积/优化（可选）
1. 使用 `--onefile` 生成单文件（首次启动慢 & 临时解压，不推荐给普通用户）：
```powershell
pyinstaller --onefile --noconsole --add-data "hnu_timetable_converter.py;." gui_app.py -n HNU2WakeUp
```
2. 安装 UPX 后添加 `--upx-dir <路径>` 压缩二进制。

### 6. 验证清单
打包后请逐一检查：
1. 双击 exe 能打开 GUI。
2. 选择 .xls / .xlsx 并转换成功，生成 outputs/。
3. 双击结果列表可打开 CSV。
4. 复制路径按钮正常。
5. 在未安装 Python 的另一台机器测试。

### 7. 自动化打包脚本（示例）
可新建 `build_exe.bat`：
```bat
@echo off
pip install --upgrade pip
pip install pyinstaller xlrd openpyxl flask
pyinstaller --noconsole --clean --add-data "hnu_timetable_converter.py;." gui_app.py -n HNU2WakeUp_GUI
echo 构建完成: dist\HNU2WakeUp_GUI
pause
```

> 针对非 Windows 系统：`--add-data` 分隔符改为 `:`，例如 `"hnu_timetable_converter.py:."`

### 8. 本仓库为什么不直接附带 exe？
1. 不同 Windows 版本/杀毒软件策略可能误报，用户本地打包可信度更高。
2. PyInstaller 产物体积较大（包含 Python 运行时），放仓库会拖慢克隆。
3. 打包可定制（是否隐藏控制台、是否 onefile），交给使用者更灵活。

历史说明：之前仓库里附带了一个较复杂的 `build_exe.bat`，为自动清理/多模式打包做了很多检测，但在部分 Windows 环境（编码/区域设置/符号输入）下容易出现批处理语法兼容问题而中断。应避免让用户把时间花在调试 bat 细节上，现已移除该脚本。

当前推荐：按上文“PyInstaller 打包”章节手动执行 1~2 条命令即可完成；必要时你可以自己创建一个最小化脚本（可选示例如下）。

可选极简脚本示例（若你仍想一键）：
```bat
@echo off
REM 最小化：仅安装必要依赖并打包 GUI
pip install pyinstaller xlrd openpyxl >nul 2>&1
pyinstaller --noconsole --clean --add-data "hnu_timetable_converter.py;." gui_app.py -n HNU2WakeUp_GUI
echo.
echo 构建完成: dist\HNU2WakeUp_GUI
pause
```
如果你需要 CLI 版本，再运行：
```bat
pyinstaller --clean --add-data "hnu_timetable_converter.py;." hnu_timetable_converter.py -n hnu_cli
```
（注意：保留脚本是否合适取决于你的使用场景；若再次遇到奇怪的 bat 报错，可以直接删掉脚本，按照手动命令逐条执行。）

## 回归测试建议（验证节次解析修正）
为确保节次覆盖逻辑（仅含“节”字才覆盖）不会导致错误：
1. 选取含以下三类课程的课表：
  - 只写周次，如“0-15周” / “3-16周”而未写“第X节”。
  - 写了“第5-6节”或“第7节”明确节次。
  - 体育或实验课含地点括号或【场地】形式。
2. 运行转换生成 CSV / Excel。
3. 检查：
  - 未写“节”字的课程开始/结束节次应等于左侧大节列对应数值（如 第二大节 => 3,4）。
  - 写“第5-6节”课程输出 5,6；写“第7节”输出 7,7。
  - 不存在把“6-16周”误成“6-16节”的记录。
4. 若发现异常：复制该单元格完整原始文本反馈即可（不需要整表）。

这样可以快速确认修正后的节次策略行为稳定。
