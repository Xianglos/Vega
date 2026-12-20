# Vega 依赖清单

本文件说明运行时需要什么，以及如何只下载而不安装。本项目只维护一份机器可读的依赖
声明：[pyproject.toml](../pyproject.toml)。其中 `project.dependencies` 声明运行依赖，
`build-system.requires` 声明构建期工具；两者就是安装脚本读取的全部依赖来源。

## 直接 Python 依赖（project.dependencies）

| 包 | 约束 | 用途 |
|---|---|---|
| `SQLAlchemy` | `>=2.0,<3.0` | 数据库引擎/连接池、SQL 标识符引用、文本 SQL 的命名参数绑定、事务边界（`engine.begin()` 一表一事务 / 一行一事务）、inspector 元数据 |
| `PyMySQL[rsa]` | `>=1.1,<2.0` | 首期 MySQL 驱动。`[rsa]` 会带入 `cryptography`，用于 MySQL 8 `caching_sha2_password` / RSA 认证 |
| `oracledb` | `>=2.0,<4.0` | Oracle 19c+ 专用后端使用的 python-oracledb 驱动（Thin 模式，不需要 Instant Client）；同时依赖 `cryptography` 和 `typing_extensions`。它是必装 Python 包，但不要求安装 Oracle 服务器 |
| `xlwings` | `>=0.33,<1.0` | 免费开源核心版：连接正在运行的 Excel、读取当前内存工作表/选区、整行插入、区域级读写与样式。不使用 PRO 功能 |
| `pywin32` | `>=306`，仅 Windows | xlwings 在 Windows 上的 COM 依赖；也用于 `scripts/python/build_addin.py` 通过 Excel COM 构建 `.xlam` |
| `openpyxl` | `>=3.1,<4.0` | 需求约定的 `.xlsx` 生态底层依赖，预留给后续文件级扩展；本期 Sheet 读写走运行中 Excel COM，不把它作为 `.xlsx` 替代读取 |
| `pandas` | `>=2.2,<3.0` | 需求约定的数据处理技术栈依赖，预留后续扩展；本期逐行严格类型校验和事务便于审计，核心转换使用标准库实现 |

构建期工具声明在 [pyproject.toml](../pyproject.toml) 的 `build-system.requires` 中：

| 包 | 约束 | 用途 |
|---|---|---|
| `setuptools` | `>=68` | PEP 517 项目构建后端及 editable 安装；`pyproject.toml` 的 `build-system.requires` |
| `wheel` | `>=0.43` | 构建 wheel / 离线 editable 安装所需的标准构建工具 |

`PyMySQL[rsa]`、`oracledb`、`pandas`、`openpyxl` 会引入传递依赖（例如 `cryptography`、`cffi`、
`pycparser`、`numpy`、`python-dateutil`、`pytz`、`tzdata`、`et_xmlfile`、
`greenlet`、`typing_extensions`）；由 pip 根据平台与 Python 版本自动解析，无需手工
逐项安装。具体解析结果随操作系统、Python 版本和发布日期不同。

[pyproject.toml](../pyproject.toml) 同时是项目打包与 editable 安装的入口，不再另设
requirements 文本清单；安装依赖和构建工具时，pip 与依赖脚本都以它为准。

## 非 pip 运行时前提

| 前提 | 说明 |
|---|---|
| Microsoft Excel 桌面版 | Windows 上已安装、可启动的桌面 Excel（Microsoft 365 / 2021 / 2019 等）。Vega 连接当前运行的 Excel 实例；xlwings 无法在无 Excel 的服务器或浏览器版 Excel 中完成当前 Sheet 读写 |
| Tcl/Tk（`tkinter`） | Python 官方 Windows 安装包自带。仅用于显示按钮文字严格为 `Confirm` / `Cancel` 的 InsertAll 确认弹窗（Delete 当前直接执行，不弹确认框）。无需 pip 安装；精简版 Python 若缺少 Tcl/Tk，确认类操作会明确报错而不是退化为错误按钮文案 |
| xlwings Add-in | 由上面的 `xlwings` 包提供，安装包内自带 `xlwings\addin\xlwings.xlam`。安装脚本直接把它复制到用户 `%APPDATA%\Microsoft\Excel\XLSTART\xlwings.xlam`；不要使用 `python -m xlwings`（0.37 没有 `__main__` 模块），也不依赖 `xlwings.exe addin install` 的 Excel COM 连接。Vega 的 VBA 通过 `'xlwings.xlam'!RunPython` 启动 Python，所以它必须启用并配置到正确的 Python 环境 |
| 构建时 VBIDE 信任访问 | 仅生成 `.xlam` 时需要：Excel Trust Center 中启用 `Trust access to the VBA project object model`。不影响日常运行时的数据库权限 |
| MySQL 事务存储引擎 | Insert / InsertAll / Delete 需要事务，目标表应使用 InnoDB 等支持事务的引擎。Vega 对 MySQL 会主动查询 `information_schema.TABLES.ENGINE`，不支持事务时拒绝执行。Oracle 表天然支持事务，不做此检查 |
| Oracle 19c+ 服务 | Oracle 后端通过 `host + port + service_name + 用户名 + 密码` 经 TCP 连接，目标账号需要相应对象的 `SELECT` / `INSERT` / `DELETE` 权限；不需要 TNS、Wallet、DB Link 或 Instant Client。支持范围和不支持类型见 [Oracle 兼容性评估](Oracle兼容性评估.md) |

不需要：xlwings PRO 许可、付费插件、数据库客户端 GUI、Node.js、Java、任何测试框架。

## 依赖获取脚本（未执行）

[scripts/fetch-dependencies.ps1](../scripts/fetch-dependencies.ps1) 通过
[scripts/python/check_requirements.py](../scripts/python/check_requirements.py) 从
[pyproject.toml](../pyproject.toml) 读取 `project.dependencies` 与
`build-system.requires`，只执行 `pip download`，把 wheel/源码包下载到 `wheelhouse/`，
**不会执行 pip install，不会创建或修改任何虚拟环境**。

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\fetch-dependencies.ps1
```

可选参数：

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\fetch-dependencies.ps1 `
  -Python "C:\Path\To\python.exe" `
  -OutputDirectory "D:\offline\vega-wheelhouse"
```

项目的开发环境、配置和 xlwings 加载项说明见 [README.md](../README.md)。所有依赖安装操作都由使用者
在需要时自行执行。

## 环境检查与自动安装脚本（未执行）

[scripts/install-dependencies.ps1](../scripts/install-dependencies.ps1) 只检查并安装
项目级依赖。

**明确不检查、不安装**（使用你已配置的用户环境与部署环境）：

- Python 本体（直接使用用户环境变量 PATH 中的 `python` 命令；不检查版本、位数、
  Tkinter，不搜索安装目录，不下载/安装 Python）；
- Microsoft Excel desktop；
- MySQL 或 Oracle 数据库（不检查服务、端口或连接）。

脚本只检查以下项目依赖：

- 项目虚拟环境 `<项目>\.venv`（可用 `-VenvPath` 改）是否存在；
- `.venv` 中的 pip 是否可用；
- `.venv` 中 [pyproject.toml](../pyproject.toml) 的 `project.dependencies` 与
  `build-system.requires` 版本约束是否满足；版本比较由
  [scripts/python/check_requirements.py](../scripts/python/check_requirements.py) 从该文件读取声明，
  使用 pip 自带的 `packaging` 完成；
- Vega 是否能从本项目的 `vega/` 目录以 editable 形式导入；
- 用户目录常见位置是否已有 `xlwings.xlam`（可用 `-SkipXlwingsAddin` 跳过）。

### 先检查、再列出计划、最后二次确认

脚本的固定执行顺序：

1. 列出检查范围与声明的 Python 依赖；
2. 只读检查缺失项，并打印每个缺失项；
3. 打印编号的 `Installation plan`，明确列出“将会安装/执行哪些环境与动作”，并显示
   `No download or installation has started yet.`；
4. 只有在这一步才通过 `Read-Host` 询问是否按计划执行，要求输入 `YES` 或 `y`；
   回车、其他输入均取消且不做任何变更；不存在跳过确认的开关；
5. 确认之后才执行：
   - `python -m venv <VenvPath>` 创建虚拟环境（仅在缺失时）；
   - 缺失 pip 时运行 `ensurepip --upgrade`；
   - `pip install` 补齐 `pyproject.toml` 的 `project.dependencies` 与
     `build-system.requires` 中缺失或不满足版本的包；
   - 以 `--no-deps --no-build-isolation --editable` 安装 Vega 项目；
   - 缺失时将 `.venv\Lib\site-packages\xlwings\addin\xlwings.xlam` 复制到
     `%APPDATA%\Microsoft\Excel\XLSTART\xlwings.xlam`；如用户 xlwings 配置不存在，
     创建 `%USERPROFILE%\.xlwings\xlwings.conf` 并写入指向 `.venv\Scripts\python.exe`
     的 `INTERPRETER_WIN` 初始配置。此步骤直接复制文件，不调用 Excel COM。

   pip 步骤带有 `--timeout 30 --retries 2`；如果通过 `-PipIndexUrl` 指定的源失败，
   脚本会自动使用默认 pip 索引重试一次。若日志长时间停在
   `Looking in indexes: ...`，请检查镜像/代理连通性或 Windows 控制台的 QuickEdit
   选择状态（按 `Esc`/`Enter` 退出选择模式）。

   不再调用 `xlwings.exe addin install`：它依赖 Excel COM 连接当前 Excel 实例，可能
   报 `AccessibleObjectFromWindow` / `WinError -2147467259`；而
   `python -m xlwings` 在 xlwings 0.37 中会报没有 `__main__` 模块。直接复制
   `xlwings.xlam` 可避开这两类问题。如果 Excel 中运行 `RunPython` 时出现 pywin32 的
   `Temp\gen_py` / `PermissionError: [WinError 5]`，关闭 Excel，删除或重命名旧的
   `%TEMP%\gen_py` 缓存，并确认 `%TEMP%` 可写后重试。

`-CheckOnly` 会完成检查并打印安装计划，但不会进入确认/执行；有缺失项时退出码为 1。
`-ListOnly` 只列范围和声明依赖，不检查。

支持模式：

```powershell
# 只列出检查范围与声明的 Python 依赖
powershell -ExecutionPolicy Bypass -File .\scripts\install-dependencies.ps1 -ListOnly

# 只检查并打印安装计划，不安装
powershell -ExecutionPolicy Bypass -File .\scripts\install-dependencies.ps1 -CheckOnly

# 检查 -> 打印计划 -> 输入 YES 后才安装
powershell -ExecutionPolicy Bypass -File .\scripts\install-dependencies.ps1
```

可用参数：`-ListOnly`、`-CheckOnly`、`-PythonPath`（默认 `python`，即用户环境中的
Python 命令/路径，用于读取 `pyproject.toml` 的依赖声明和创建 venv）、`-VenvPath`、
`-PipIndexUrl`（可选，传给 pip 的 `--index-url`，例如
`https://pypi.tuna.tsinghua.edu.cn/simple`）、`-SkipXlwingsAddin`。安装过程只会改动
项目 `.venv`、pip 包以及可能的 xlwings 加载项文件；需要只读时使用 `-CheckOnly` 或
`-ListOnly`。

## 用户发行包中的运行时依赖

开发环境仍按上面声明的 `project.dependencies` 完整安装。面向最终用户的
`scripts\package-release.ps1` 生成便携运行时，只复制源码实际导入的依赖闭包：
`SQLAlchemy`、`PyMySQL[rsa]`、`oracledb`（及其 `cryptography`/`cffi`/`pycparser`）、`xlwings`、
`pywin32` 和 `typing-extensions`，并带 CPython 标准库与 Tcl/Tk。`pandas`、`openpyxl`
及其传递依赖（`numpy`、`python-dateutil`、`pytz`、`tzdata`、`et_xmlfile`）当前不参与
运行时；`pip`、`setuptools`、`wheel` 也不进入发行包。以后若源码开始导入这些包，应同步
更新打包脚本和说明。详见[打包用户发行版](打包发行版.md)。
