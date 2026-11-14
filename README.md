# docx 批量替换（Word 文档批量替换工具）

把一个文件夹里所有 Word 文档（.docx）中的某段文字统一替换成另一段文字——正文、表格、页眉、页脚一次搞定，处理前自动备份，全程本地运行。

![Version](https://img.shields.io/badge/version-1.1.0-blue) ![Platform](https://img.shields.io/badge/platform-Windows-lightgrey) ![License](https://img.shields.io/badge/license-MIT-green)

## 直接使用（不需要装 Python）

1. 下载 `dist/docx批量替换.exe`（约 16 MB）；
2. 双击运行，无需安装；
3. 第一次运行弹蓝色提示框时点「更多信息」→「仍要运行」。

👉 **新手请先读 [操作说明.md](操作说明.md)**：包含五分钟上手流程、备份机制详解、"哪些位置替换不到"的完整清单和 14 条 FAQ。

## 功能

- **批量替换**：一个文件夹（可含子文件夹）内全部 .docx 的指定文字统一替换；
- **覆盖范围**：正文段落、表格、页眉、页脚；
- **自动备份**：改写前逐份备份，保留原目录层级，`backup_` 开头的文件夹不会被重复处理；
- **测试查找**：正式处理前先只读扫描，列出命中文件，避免误操作；
- **正则表达式**：支持捕获组引用（`\1`），可做"第 N 期 → 第 N 轮"这类批量改写；
- **大小写选项**：区分 / 不区分大小写（不区分时所有位置全部替换）；
- **保留格式**：替换沿用所在位置的字体、加粗、颜色等格式；
- **处理日志**：逐文件记录结果，可按级别筛选、保存、复制。

## 明确不支持的位置

| 位置 | 说明 |
|---|---|
| 旧版 .doc 文件 | 会扫描并计入「跳过.doc」，但无法处理，需先另存为 .docx |
| 超链接显示文字 | 测试查找能看到，替换动不了 |
| 嵌套表格（表格里的表格） | 处理不到 |
| 文本框 / 形状里的文字 | 处理不到 |

## 从源码运行

依赖 Python 3.8+：

```bash
pip install python-docx
python reminder_app.py
```

可选：安装 `sv-ttk` 后界面自动切换为深色主题（`pip install sv-ttk`）。

## 从源码打包

```bash
pip install python-docx pyinstaller
package.bat        # 或：pyinstaller --clean --noconfirm "docx批量替换.spec"
```

产物在 `dist/docx批量替换.exe`。

## 目录结构

```
├── reminder_app.py          # 全部源码（单文件，tkinter + python-docx）
├── docx批量替换.spec         # PyInstaller 打包配置（datas 仅含图标）
├── package.bat              # 一键打包脚本
├── word_icon.ico            # 程序图标
├── dist/
│   └── docx批量替换.exe     # 编译好的 Windows 程序
├── examples/练习文档/        # 5 份练习用 .docx（查找 项目编号 A-100 → A-200）
├── 操作说明.md               # 面向新手的完整操作说明
└── README.md
```

## v1.1.0 主要改动

- 修复 Word 把文字拆块存储时漏替换却报"已修改"的核心缺陷；
- 修复不区分大小写时只替换第一处；
- 修复不同子文件夹同名文件的备份互相覆盖；
- 空查找内容拦截、备份失败即跳过、`~$` 锁文件过滤；
- 「保留文本格式」「日志级别筛选」「测试查找」三个失效控件真实生效。

完整变更见 [操作说明.md](操作说明.md) 第十四节。

## 隐私

软件不联网、不上传、不写注册表与配置文件；删除 exe 即完全卸载。

## 许可

MIT License
