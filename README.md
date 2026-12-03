# 聊天记录总结

把 QQ 群导出的聊天记录 Excel 变成一份可读的 Word 分析报告。全程本地处理，不联网。

[![Release](https://img.shields.io/github/v/release/Agoni-UI/chat-summary?label=release)](https://github.com/Agoni-UI/chat-summary/releases) [![License: MIT](https://img.shields.io/badge/license-MIT-blue)](LICENSE)

![界面预览](界面预览.png)

## 功能

- **拖拽即用**：把 xlsx 拖进窗口即可，自动填写群名称与输出路径
- **六章报告**：群概况 / 消息结构 / 活跃度 / 讨论主题 / 资源分享 / 结语
- **真实统计**：消息量、类型占比、24 小时与星期分布、发言排行、单日峰值、关键词命中、自动高频词、资源类型与体积、文件主题归类
- **大文件不卡**：87,000+ 条消息约 8~15 秒，解析在后台线程，界面不冻结

## 下载

不想自己打包就直接下：[最新 Release](https://github.com/Agoni-UI/chat-summary/releases/latest) 里的 chat-summary_v1.0.0_win64.zip，解压双击 exe 即可，无需装 Python。

## 使用

1. 双击 `dist\聊天记录总结\聊天记录总结.exe`（需与 `_internal` 同目录，或解压 `release\聊天记录总结_v1.0.zip`）
2. 拖入聊天记录 xlsx
3. 点「开始生成」，完成后自动打开报告

也可以把 xlsx 直接拖到 exe 图标上启动。

## 输入格式

QQ 群聊天记录导出工具产生的 xlsx，包含以下工作表（缺表则跳过对应章节）：

| 工作表 | 列 |
| --- | --- |
| 聊天记录 | 序号 / 时间 / 发送者 / 发送者QQ号 / 消息类型 / 消息内容 / 是否撤回 / 资源数量 |
| 统计信息 | 统计项目 / 数值 |
| 发送者统计 | 排名 / 发送者 / QQ号 / UID / 消息数量 / 占比(%) |
| 资源列表 | 序号 / 时间 / 发送者 / 发送者QQ号 / 资源类型 / 文件名 / 大小(字节) / URL |

时间列为 ISO8601 UTC（结尾 `Z`），统计时统一换算为北京时间（UTC+8），避免跨日错位。

## 目录

```
chat-summary/
├─ ChatSummaryApp.py     # 图形界面（PyQt5）
├─ chat_core.py          # 统计 + Word 生成核心，词表与章节在这里改
├─ logo.ico
├─ 界面预览.png
├─ 使用说明.txt
├─ 打包.bat              # 一键打包 onedir 版本
├─ build/ dist/          # 打包产物（已 gitignore）
└─ release/              # 发布用 zip（已 gitignore）
```

## 自定义

- 换群 / 换领域：改 `chat_core.py` 顶部 `DOMAIN_KEYWORDS`
- 换章节或排版：改同文件 `build_doc()`
- 调排行数量：界面里 Top N（5~50），或命令行 `--limit-top`

## 打包

```bat
打包.bat
```

等价的 PyInstaller 命令（onedir，启动更快）：

```powershell
pyinstaller --noconfirm --clean --windowed --onedir `
  --name 聊天记录总结 `
  --collect-submodules openpyxl --collect-submodules docx --collect-data docx `
  --hidden-import lxml._elementpath --hidden-import lxml.etree `
  --exclude-module tkinter --exclude-module PIL `
  --exclude-module PyQt5.QtWebEngineWidgets --exclude-module PyQt5.QtWebEngineCore `
  --exclude-module PyQt5.QtQml --exclude-module PyQt5.QtQuick `
  --icon logo.ico ChatSummaryApp.py
```

## 依赖

- Python 3.10+（开发环境 3.14）
- `openpyxl`、`python-docx`、`PyQt5`、`PyInstaller`

## 自检

```powershell
聊天记录总结.exe --selftest "群聊.xlsx" "输出.docx"
```

返回码 0 即通过，结果写入输出目录的 `selftest.log`。

## License

[MIT](LICENSE) © 2026 Agoni-UI

## 自动总结（每日）

`聊天记录总结.exe --scan` 会读取同目录的 `自动总结.json`，扫描里面配置的目录：

- 发现**新增或更新过**的聊天记录 xlsx，就生成总结，写回 Excel 同目录（文件名加 `_总结.docx`）
- 已生成过且源文件没变的跳过；源文件更新后自动覆盖重算
- 只处理带「聊天记录」工作表的导出文件，普通表格一律跳过，不会产出空报告
- 单文件立即出报告：`聊天记录总结.exe --auto "群聊.xlsx"`

安装计划任务（每天 23:30 + 每次登录各跑一次，错过时间会自动补跑）：

```powershell
$exe = "E:\...\聊天记录总结.exe"
$action  = New-ScheduledTaskAction -Execute $exe -Argument '--scan' -WorkingDirectory (Split-Path $exe)
$trigger = @((New-ScheduledTaskTrigger -Daily -At 23:30), (New-ScheduledTaskTrigger -AtLogOn))
Register-ScheduledTask -TaskName '聊天记录总结-每日扫描' -Action $action -Trigger $trigger -RunLevel Limited
```

配置示例（首次运行 `--scan` 会自动按本机目录生成）：

```json
{
  "监听目录": [
    "E:\\office work\\Chat\\QQ\\Tencent Files",
    "E:\\office work\\Chat\\QQ\\Downloads",
    "E:\\office work\\Edit\\Obsidian Vault\\考研"
  ],
  "包含子目录": true,
  "输出到同目录": true,
  "忽略更早(秒)": 30,
  "日志": "C:\\Users\\<你>\\AppData\\Roaming\\chat-summary\\自动总结.log",
  "状态": "C:\\Users\\<你>\\AppData\\Roaming\\chat-summary\\state.json"
}
```

注意：QQ 本体只存数据库（`nt_db` / `nt_data`），不会自己产出 xlsx。所以“每天自动总结”的前提是**导出工具把当天的聊天记录导出到这个目录**；导出文件一落地，计划任务就会接手。