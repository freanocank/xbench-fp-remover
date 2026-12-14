# Xbench 误报清理工具

中文 | [English](README_EN.md)

从 Xbench QA 报告中批量删除已标记为误报的条目，保留原文件格式与样式。

先准备两份报告。**对照文件**里要有审校人员标好的误报，**待处理文件**是要清理的报告。还没有人工标记时，可以先用[误报筛查工具](https://github.com/freanocank/xbench-fp-filter)辅助判断。

## 清理第一份报告

有安装包时，双击 `dist\Xbench误报清理工具\Xbench误报清理工具.exe`。从 GitHub 下载源码后，可以在安装了 Python 3.9 或更新版本的 Windows 上运行 `run.bat`。处理 `.xls` 还需要 Excel 或 WPS。

先拖入对照文件，再拖入待处理文件。完成后，在待处理文件旁打开文件名带 `_cleaned` 的副本，核对删除行数。两份原文件都保留。详见[操作指南](docs/操作指南.md)。

需要图文说明时，下载 [PM 使用指南](docs/Xbench误报清理工具_PM使用文档.html)，用浏览器打开 HTML 文件。

## 原理

1. 读取**对照文件**（已由审校人员在 Comments 列标注误报）
2. 提取所有 `(source_text, target_text, check_type)` 三元组作为删除依据
3. 在**待处理文件**副本上删除匹配行及其孤立标题行
4. 输出 `_cleaned` 文件，原文件不变

匹配条件：source + target + check_type 三项完全一致。

误报标记关键词（大小写不敏感）：
- `误报` / `false positive`：子串匹配（出现即命中）
- `FE` / `FP`：仅作**独立词**匹配（前后非字母），不会命中 `Cafe`/`safe`/`effet` 等普通词内部

## 环境要求

- 打包 exe 已包含 Python 和 pywin32，普通用户不需要安装全局 Python
- `.xls` 文件写入仍需要本机安装 Microsoft Excel 或 WPS，并能正常使用 COM
- `.xlsx` 文件不需要 Excel/WPS
- 找不到 exe 时，`run.bat` 才使用宿主 Python 创建项目本地 `.venv`；启动前会清空 `PYTHONHOME` 和 `PYTHONPATH`，不会复用 agent 注入的 site-packages

## 目录结构

| 路径 | 用途 |
|------|------|
| `run.bat` | 普通用户备用启动入口，优先运行已打包 exe |
| `build_exe.bat` | 技术人员打包入口 |
| `remove_fp.py` | 核心清理逻辑、命令行入口和双击交互入口 |
| `tools/` | 打包辅助脚本和 macOS `.xls` 测试入口 |
| `input/` / `output/` | 示例输入和输出 |
| `docs/操作指南.md` | 用户与技术人员操作说明 |
| `docs/开发文档.md` | 架构、匹配规则、格式适配、事务安全与构建维护说明 |
| `docs/测试用例文档.md` | 自动化、真实文件回归和 Windows Excel/WPS 验收用例 |
| `docs/Xbench误报清理工具_PM使用文档.html` | 面向 PM 的图文操作指南 |
| `tests/` | 自动化测试 |

## 生成 exe（技术人员）

```
build_exe.bat
```

`requirements.txt` 是运行依赖；`requirements-build.txt` 是打包依赖；`requirements-test.txt` 是测试依赖。运行与打包支持 Python 3.9+，当前测试依赖需要 Python 3.10+。

生成后 exe 位于：

```
dist\Xbench误报清理工具\Xbench误报清理工具.exe
```

`run.bat` 会优先启动这个 exe；找不到 exe 时才用宿主 Python 创建隔离的 `.venv`。`build_exe.bat` 同样使用独立的 `.build-venv`，避免把全局环境中损坏或错误版本的 pywin32 打进 exe。

## 命令行方式（技术人员）

```
run.bat --ref <对照文件> --input <待处理文件> [--output <输出路径>]
```

示例：

```
run.bat --ref "已修改-Xbench_QA.xls" --input "Xbench_QA.xls"
```

`run.bat` 会把参数转发给打包 exe 或隔离的 `.venv`。默认输出路径为 `<输入文件名>_cleaned.<ext>`；自定义输出不得与对照文件或待处理文件相同，扩展名必须与待处理文件一致。

## COM 诊断

处理 `.xls` 前可运行只读诊断，不打开或修改工作簿：

```bat
dist\Xbench误报清理工具\Xbench误报清理工具.exe --diagnose-com
```

隔离备用入口：

```bat
run.bat --diagnose-com
```

诊断会显示当前解释器、是否为打包版、`PYTHONHOME`/`PYTHONPATH` 是否已设置、pywin32 是否完整，以及 `Excel.Application`、`Ket.Application` 各自的检测结果。不会输出环境变量的具体内容。依赖完整且至少一个 COM 引擎可创建时退出码为 `0`，否则为 `1`。

## macOS（技术人员测试）

`.xls` 写入原走 Windows COM，Mac 没有。`tools/run_mac.py` 使用 LibreOffice 无头转换 `.xls→.xlsx` → openpyxl 删行 → 转回 `.xls`。转换会尽量保留格式，但可能改变行高、列宽、字体或分页，不等同于 Excel/WPS 原生写回。

前置：`brew install --cask libreoffice`

```
python3 tools/run_mac.py --ref <对照文件.xls> --input <待处理文件.xls> --output <输出.xls>
```

ref 仍按 `.xls` 经 xlrd 读取，无需转换。

## 支持格式

| 格式   | 读取     | 写入                |
|--------|----------|---------------------|
| `.xls` | xlrd     | Excel/WPS COM       |
| `.xlsx`| openpyxl | openpyxl            |

## `.xls` 写入排查

`.xls` 的风险点在原生写回。正式工具会对每次 COM 尝试创建独立的系统临时副本，先用 Excel，瞬时操作失败时从原始副本重试一次，再按同样规则回退 WPS。只有保存、Close、Quit、临时目录清理和内容校验全部成功，才替换最终输出；否则会报告具体引擎、尝试次数和失败阶段，不覆盖已有结果。

先运行 `--diagnose-com`，再按错误分类处理：

| 错误分类 | 含义 | 处理方式 |
|----------|------|----------|
| pywin32 组件异常 | 当前 Python 加载到残缺或错误版本的 `pywintypes/pythoncom` | 优先运行打包 exe；Python 备用入口删除 `.venv` 后重新运行 `run.bat` |
| Excel/WPS COM 无法启动 | 两个 ProgID 都无法创建 | 检查 Excel/WPS 是否完整安装、COM 是否注册、公司策略是否拦截 |
| 打开或保存失败 | COM 已启动，工作簿操作失败 | 关闭 Excel/WPS、输出文件和同步软件后重试 |
| 输出校验失败 | 实际删除结果与预计算不一致 | 会尝试删除临时错误输出，已有结果不会被覆盖；清理失败会单独报告 |

事故记录表明，宿主 Python 有时能够解决问题，是因为它提供了干净且完整的 pywin32，而不是因为“全局 Python 解除了 sandbox”。反过来，也不能在未做诊断时直接断言 sandbox 阻止了 COM。应依次检查解释器环境、pywin32、COM ProgID、文件状态，最后才判断系统策略。

agent 必须调用本目录中的正式工具：优先 `run.bat` 或打包 exe；直接运行源码时只能使用项目 `.venv` 中的 Python。不要让 agent 临时新建 openpyxl 脚本处理或重建 `.xls`；`openpyxl` 不能直接写 `.xls`，重建通常会丢颜色和格式。

如果原生 COM 确实不可用，可单独使用 LibreOffice 转换链路或改交付 `.xlsx`；本工具不会静默降级并生成可能变形的 `.xls`。

## 输出说明

运行后窗口会显示：
- 对照文件识别到的误报三元组数量
- 待处理文件中将删除的行数（数据行 + 孤立标题行）
- 输出文件路径

## 注意事项

- `.xls` 文件写入需要本机安装 Excel 或 WPS，且相关文件不能处于打开状态
- 对照文件和待处理文件的 check_type 必须一致（来自同一版本 Xbench 导出）
- 脚本只删行，不修改任何单元格内容
