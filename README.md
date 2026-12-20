# Vega

Vega 是一个 Excel 加载项，用来把当前工作表里的数据表块与 MySQL 或 Oracle 19c+ 数据库连接起来。安装后，Excel 功能区会多出一个 **Vega** 选项卡；不需要先保存工作簿，也不需要打开数据库客户端，就可以在 Excel 里查询、追加、替换和删除数据库记录。**Database** 区域还带有一个 **Data Source** 下拉框，用于在 `vega.json` 的多个数据库连接之间切换。

MySQL 和 Oracle 是两套独立后端，均在 `vega.json` 的 `connections` 中用 `driver` 选择：MySQL 使用 `mysql+pymysql`，Oracle 使用 `oracle+oracledb`。某个表最终使用哪个连接（表规则的 `connection` 可以覆盖下拉框），就调用哪个后端；同一份配置可以同时包含两种连接，`InsertAll` 也按表逐个分发。Oracle 专用行为见下面的 [Oracle 19c+ 专用后端](#oracle-19c-专用后端)。

四个按钮的分工如下：

| 按钮 | 处理范围 | 结果 | 执行前确认 |
|---|---|---|---|
| **Fetch** | 当前选中的表格块 | 把数据库查询结果写入工作表，可继续编辑 | 否 |
| **Insert** | 当前选中的表格块 | 把编号的数据行追加到数据库 | 否 |
| **InsertAll** | 当前工作表的全部表格块 | 对每张表先删除全部旧记录，再写入工作表数据 | 是 |
| **Delete** | 当前选中的表格块 | 按表配置的条件删除数据库记录 | 否 |

> **先看这里：数据库操作不能靠 Excel 撤销。** `InsertAll` 会清空目标表的全部现有数据；`Delete` 点击后会直接删除匹配记录，不弹出确认框。执行前请确认 **Data Source** 下拉框和确认框中显示的是正确的数据源，并保留可恢复的备份。

`Replace` 不是独立按钮。它只作为 `InsertAll` 内部对每张表执行的“清空后重写”动作。

## 开始之前

从源码安装或开发时，请准备：

- Windows 和已安装的桌面版 Microsoft Excel；
- Python 3.10 或更高版本，建议使用带 Tcl/Tk 的官方 Windows 安装包；
- 一个可连接的 MySQL 数据库（目标表使用 InnoDB 等支持事务的存储引擎），或者一个可连接的 Oracle 19c+ 数据库；以及目标表的查询、插入、删除权限。Oracle 按“主机 + 端口 + service_name + 用户名 + 密码”通过 python-oracledb Thin 模式接入，不需要 Instant Client；TNS、SID、Wallet 和同义词反射不在本期支持范围。
- Vega 会拒绝在不支持事务的 MySQL 表上执行写入和删除；Oracle 表不需要这项 MySQL 存储引擎检查。

使用时不需要付费版 xlwings PRO。

## 使用已构建的发行包

如果拿到的是维护者生成的 `vega-<版本>-win-<架构>.zip` 用户发行包，**不需要安装 Python、安装 pip 或执行任何构建步骤**。把 ZIP 整个解压到固定目录，关闭所有 Excel 窗口，在该目录打开 PowerShell 执行 `powershell -ExecutionPolicy Bypass -File .\install.ps1`，再按包内 `README.md` 填写 `config\vega.json` 即可。安装器会部署随包附带的 `Vega.xlam`、`xlwings.xlam` 并配置便携 Python 运行时。

本文下面的“首次安装”和“生成 Vega 加载项”面向源码开发环境。维护者从已构建的加载项制作发行包的说明见[打包用户发行版](docs/打包发行版.md)，入口脚本是 [scripts/package-release.ps1](scripts/package-release.ps1)，使用 `powershell -ExecutionPolicy Bypass -File .\scripts\package-release.ps1` 运行。

## 首次安装

以下命令都在源码项目文件夹中打开 PowerShell 后执行，面向源码检出和维护者。如果你使用的是上一节的用户发行包，请按包内说明在发行包根目录执行 `powershell -ExecutionPolicy Bypass -File .\install.ps1` 安装，不需要执行这些步骤。

### 1. 准备运行环境

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\install-dependencies.ps1
```

脚本先检查缺少哪些组件，列出安装计划，只有输入 `YES` 或 `y` 后才会开始安装。它会建立项目使用的 `.venv` 环境、安装 Vega 及其依赖，并准备 xlwings 的 Excel 加载项。它不会替你安装 Python、Excel 或数据库服务器。

### 2. 生成 Vega 加载项

先关闭所有 Excel 窗口。在 Excel 的“文件 → 选项 → 信任中心 → 信任中心设置 → 宏设置”中勾选 **Trust access to the VBA project object model**，然后执行：

```powershell
.\scripts\build-addin.cmd
```

完成后会生成 `addin\Vega.xlam`。这个步骤只在首次安装或升级加载项时需要。

### 3. 在 Excel 中启用加载项

1. 打开 Excel，进入“文件 → 选项 → 加载项”。
2. 在底部的“管理”中选择“Excel 加载项”，点击“转到”。
3. 点击“浏览”，选择项目中的 `addin\Vega.xlam`，点击“确定”。
4. 确认 **Vega** 已勾选。安装脚本已经把 xlwings 加载项放到 Excel 的启动目录，它会随 Excel 自动加载；如果加载项列表中也有 xlwings，请一并启用。
5. 关闭并重新打开 Excel。

Excel 功能区出现 **Vega** 选项卡，里面的 **Database** 区域有 `Data Source` 下拉框和带图标的 `Fetch`、`Insert`、`InsertAll`、`Delete` 四个按钮，就表示安装完成。按钮图标使用 Office 内置图标（刷新、插入行、插入表格、删除），无需额外图片文件。

## 配置数据库和表

Vega 的运行配置放在项目中的 `config\vega.json`。如果该文件还不存在，可以把 `config\vega.example.json` 复制一份并改名为 `vega.json`。文件必须是 UTF-8 编码的 JSON。

**基本配置只需要程序选项和数据库连接，不在配置文件里放表结构。** 数据库表有哪些字段、字段是什么类型、长度、是否可为空、主键和字段注释，全部由 Vega 在每次操作时从数据库实时读取。Excel 中的 ColumnID 直接使用数据库字段名，不需要在配置文件中重复声明字段或类型。

### 数据库连接

不建议把数据库密码直接写在配置文件里。推荐先设置环境变量，再完全退出并重新打开 Excel：

```powershell
setx VEGA_DB_PASSWORD "你的数据库密码"
```

一个只包含数据库连接的配置如下：

```json
{
  "connections": {
    "main": {
      "driver": "mysql+pymysql",
      "host": "127.0.0.1",
      "port": 3306,
      "database": "your_database",
      "user": "your_user",
      "password": "${VEGA_DB_PASSWORD}",
      "charset": "utf8mb4",
      "pool_pre_ping": true,
      "pool_recycle": 1800,
      "echo": false
    }
  }
}
```

`connections` 中至少要有一个连接，名称可以自己取，例如 `main`、`reporting`，并且可以同时配置多个命名数据源；它们会按配置顺序出现在工具栏的 **Data Source** 下拉框中。例如：

```json
{
  "connections": {
    "main": {
      "driver": "mysql+pymysql",
      "host": "127.0.0.1",
      "port": 3306,
      "database": "schm_pm",
      "user": "your_user",
      "password": "${VEGA_DB_PASSWORD}",
      "charset": "utf8mb4"
    },
    "reporting": {
      "driver": "mysql+pymysql",
      "host": "reporting-db.example.com",
      "port": 3306,
      "database": "reporting",
      "user": "report_reader",
      "password": "${VEGA_REPORTING_PASSWORD}",
      "charset": "utf8mb4"
    }
  }
}
```

常用设置包括：

- `host`、`port`、`database`、`user`、`password`：数据库地址、端口、库名和账号；
- `password` 可以写成 `${环境变量名}`，由 Vega 在运行时读取；
- `charset` 必须保持为 `utf8mb4`，这样中文、日文和其他 Unicode 字符不会乱码。

Oracle 连接使用另一种形式：把 `driver` 设为 `oracle+oracledb`，用 `service_name` 代替 `database`，端口省略时默认 1521。Oracle 连接不接受 MySQL 的 `database`、`charset` 或 `url` 字段，两种形式混用会在加载配置时明确报错；`password` 同样支持 `${环境变量名}` 展开：

```json
{
  "connections": {
    "oracle_main": {
      "driver": "oracle+oracledb",
      "host": "127.0.0.1",
      "port": 1521,
      "service_name": "ORCLPDB1",
      "user": "VEGA_USER",
      "password": "${VEGA_ORACLE_PASSWORD}",
      "pool_pre_ping": true,
      "pool_recycle": 1800,
      "echo": false
    }
  }
}
```

`service_name` 与表所属的 schema/owner 是两个概念：前者属于连接配置，后者仍由表规则的 `schema` 或 `schema.table` 指定。Oracle 连接池设置 `pool_pre_ping`、`pool_recycle`、`echo` 与 MySQL 同名同义。`config\vega.example.json` 同时展示了 MySQL 和 Oracle 两种连接；不需要的连接可以删除。`oracledb` 是必装 Python 依赖，但只有实际选择或配置使用 Oracle 连接时才会尝试连接 Oracle。

`config\vega.example.json` 还展示了连接池和 Fetch 配色。若不需要 Fetch 应用表头配色和边框等主要样式，可以把 `app.style.enabled` 设为 `false`。

### 切换数据源

用 **Vega → Database → Data Source** 下拉框选择当前数据源：

- `Fetch`、`Insert`、`InsertAll`、`Delete` 都会使用所选连接；没有在 `tables` 中单独配置 `connection` 的表 ID，会在当前数据源中按表名查找。
- 如果某个表规则里显式写了 `connection`，该表固定使用规则中的连接，不受下拉框切换影响。
- 选择会按 Windows 用户保存在本机，重新打开 Excel 后沿用上次选择。第一次使用或保存的连接已不存在时，优先使用 `main`，没有 `main` 时使用第一个连接。
- 修改 `connections`（新增、改名、删除或调整顺序）后，需要完全退出并重新打开 Excel，下拉框才会刷新。

### 表 ID 与数据库表

Excel 的 B 列填写的是**表 ID**。没有额外的表级规则时，表 ID 就是数据库中的物理表名，Vega 在 **Data Source** 下拉框当前选择的数据源中查找它。例如当前选择 `reporting`，在 B 列填写 `orders`，Vega 就读取 `reporting` 连接中的 `orders` 表，并根据数据库返回的真实字段读写。

因此，使用 `Fetch`、`Insert` 和 `InsertAll` 不需要在配置文件中声明任何表或字段。MySQL 后端的 `ColumnID` 必须与数据库字段名完全一致；Oracle 后端优先匹配真实字典名称，并接受不区分大小写的唯一匹配（仅大小写不同的多个列会报告歧义）。数据库中的字段改名后，也要同步修改 Excel 第 2 行。

### 可选：表级查询与删除规则

`Delete` 必须知道删除条件。若表 ID 与数据库表名不同、需要把多张表放到不同连接，或需要限定 `Fetch` 的查询范围，也可以在配置中增加 `tables`。**这里的 `tables` 只是行为规则，不是表结构**：它不声明字段列表、字段类型、长度、主键或约束。

下面只展示 `tables` 部分，实际使用时应放在完整配置的最外层对象中：

```json
{
  "tables": {
    "orders": {
      "connection": "main",
      "table": "sales_orders",
      "table_comment": "订单",
      "fetch": {
        "columns": ["order_no", "customer", "amount", "status"],
        "where": [
          {"field": "status", "op": "=", "value": "open"}
        ],
        "order_by": [
          {"field": "order_no", "direction": "asc"}
        ]
      },
      "delete_condition": [
        {"source": "sheet", "column_id": "order_no"}
      ]
    }
  }
}
```

- `connection` 指定该表固定使用的数据库连接（它优先于工具栏的 **Data Source** 下拉框），`table` 指定物理表名，也可以写成 `schema.table`。
- `table_comment` 可以覆盖 Fetch 时显示的表注释。
- `fetch` 可以省略；省略时查询并输出数据库中的全部字段。`fetch.columns` 只用于选择 Fetch 输出哪些数据库字段及其顺序，并不是字段定义；`where` 是查询条件列表，多个条件用 AND 连接，支持 `=`、`!=`、`<`、`<=`、`>`、`>=`、`like`、`not_like`、`in`、`not_in`、`is_null`、`is_not_null`；`order_by` 控制排序；Fetch 不设置行数上限，返回查询匹配的全部行。
- `delete_condition` 是一个条件列表，各条件用 AND 连接。**来自工作表**的 `{"source": "sheet", "column_id": "order_no"}` 会取当前表格块活动数据区中这一列的全部非空值，去重后删除数据库中该字段等于其中任一值的记录；每个活动数据行在该列都必须有值，一张表最多配置一个这种条件。**固定条件** `{"source": "fixed", "field": "status", "value": "closed"}` 删除所有满足固定条件的记录，还可以加 `type` 指定比较时使用的类型。固定条件范围可能很大，请谨慎使用。
- 没有配置 `delete_condition` 的表会拒绝 Delete，绝不会无条件清空整表。例如，要删除 Excel 中列出的订单，并且只删除状态为 `closed` 的记录，可以同时配置工作表条件和上面的固定条件。

如果用环境变量 `VEGA_CONFIG` 指定了另一个配置文件，Vega 会读取那个文件。建议把变量值设为配置文件的绝对路径，并在设置后重新启动 Excel。

## 日常使用

1. 在 **Vega → Database → Data Source** 下拉框中确认/切换要操作的数据源。
2. 打开工作簿，切换到要操作的工作表。Vega 读取的是 Excel 内存中的最新内容，**不需要先保存文件**。
3. 对于 `Fetch`、`Insert`、`Delete`，只在 **B 列**中单击一个写着有效表 ID 的单元格。不能选中多个单元格、整行或整列，也不能选中 A 列、C 列或更靠右的列；选错时 Vega 会给出英文警告并停止，不访问数据库，也不修改工作表。
4. `InsertAll` 不需要选中表 ID 单元格，它总是处理当前活动工作表的全部表格块。
5. 点击功能区中的对应按钮。成功结果显示在 Excel 左下角状态栏；警告和错误用弹窗显示。

### Fetch：从数据库查询到工作表

选中 B 列的表 ID 单元格后点击 **Fetch**。

- 只读取数据库，不会修改数据库或工作簿中的其他表格块。
- 先刷新表注释、`ColumnID` 行和 `Comment` 行，然后把本次查询结果写在 `Comment` 行正下方。
- 默认输出数据库中的全部字段；如果配置了可选的表级查询规则，则按其中 `fetch.columns` 的顺序输出字段。Fetch 不设置行数上限，返回查询匹配的全部行；如果结果超出工作表可容纳的行数，会在写入前报错，不会截断结果。
- 本次结果之后会插入两行空白分隔行，再接到原有内容；原有数据行和下方其他表格块只是整体下移，不会被删除。重复 Fetch 会继续保留之前的结果。
- **空白分隔行会结束当前数据区。** `Insert`、`Delete` 和 `InsertAll` 只读取从 `Comment` 下方开始、A 列序号连续为数字的那一段，不会越过空白行把下方旧数据一并写入。如果想让旧行重新成为当前数据，需要删除中间的空白分隔行，并保证各数据行 A 列的数字序号连续。
- 查询没有结果时，仍会刷新表头元信息，但不插入数据行，并提示 `The query returned no results.`。
- 查询或读取元数据失败时，不会改动工作表。

### Insert：把工作表行追加到数据库

选中 B 列表 ID 单元格后点击 **Insert**。

- 读取该表格块中、A 列序号连续为数字的数据行，按第 2 行的 ColumnID 找到对应数据库字段后追加记录。不读取表头、注释或 A 列序号，也不会修改数据库中的已有记录。
- 不修改工作表，也不会把数据库生成的主键或默认值回填到 Excel。
- 每一行单独提交：成功一行就保留一行；遇到类型错误、必填值为空、字段超长或唯一键冲突时，该行回滚，停止处理后面的行，并提示失败的 Excel 行号、原因以及此前已成功插入的行数。前面已经插入的行不会撤回。
- 重复点击会把同样的数据再插入一次，操作前不会弹确认框。
- 只包含 ColumnID 行列出的字段；没有列出的数据库字段必须允许为空，或者由数据库提供默认值、自增值。数据库为必填的字段不能省略。
- 空单元格按 `NULL` 处理。不可为空的字段遇到空值会报错；数字、日期、布尔值等按数据库字段类型校验，转换失败会指出具体的 Excel 行和列。数字字段不接受带小数的值，日期和时间建议使用 Excel 日期或常见日期格式。

### InsertAll：替换当前工作表的全部表

不需要选中特定单元格，直接点击 **InsertAll**。Vega 会扫描**当前活动工作表**的全部表格块，不会处理其他工作表。

执行分为三个阶段：

1. **预检查**：识别所有结构完整、A 列为 `Table`、B 列有表 ID 的表格块；检查每个表 ID、字段列、表头和所有数据行。若同一表 ID 在当前工作表重复出现，或任意一块格式、字段、类型有误，整次操作会停止，**不会删除或插入任何数据**。没有找到表格块时也会直接停止。
2. **一次确认**：预检查全部通过后，弹出一个英文警告框，列出要处理的表、目标表名、数据源、预计删除的现有行数、预计写入的行数。只有点击 `Confirm` 才会继续；点击 `Cancel` 或关闭窗口不会修改数据库。
3. **逐表替换**：按表格块从上到下的顺序处理。对每张表先用一个事务删除该表**全部现有记录**并提交，再把该表格块中 A 列序号连续为数字的行逐行插入，每行单独提交。

注意以下后果：

- 这里不看 `delete_condition`，删除的是目标物理表的全部记录，也包括没有出现在 Excel 中的记录。
- 如果某个表格块只有表头、没有带数字序号的数据行，它仍会被替换：目标表会被清空，插入 0 行。确认框会对此给出警告。
- 各表、各行之间没有统一的回滚。删除成功后，如果后面的某一行因约束或类型问题插入失败，已经完成的删除和插入都会保留，后面的行和表不再处理；更早完成的表也不会恢复。失败信息会指出失败的表、Excel 行号和已写入的行数。
- 这不是 Upsert。删除后重新插入可能产生新的自增主键，也可能触发数据库的级联删除或触发器。**执行前请确认已备份，尤其是目标表很多或数据很重要时。**

### Delete：按条件删除数据库记录

选中 B 列表 ID 单元格后点击 **Delete**。

- **当前版本点击后直接执行，不会弹出确认框。** 执行前请检查表配置的删除条件和表格块中的数据。
- 只删除数据库记录，不修改工作表；它不是清空整表的操作，没有配置 `delete_condition` 时一律拒绝执行。
- 固定条件按配置直接匹配数据库记录；工作表条件取当前数据区指定 ColumnID 列的全部非空值，去重后删除匹配其中任一值的记录。多个条件同时满足才会命中。
- 命中 0 行时提示 `No matching records found.`，不修改数据库。
- 命中记录的删除在同一个事务中完成：全部成功才提交，失败则全部回滚。

## 数据与提示

- 支持中文、日文等 Unicode 数据、表 ID、ColumnID 和注释；MySQL 连接强制使用 `utf8mb4`，Oracle 数据库字符集建议使用 `AL32UTF8`。
- Excel 的公式会按计算结果读取，公式本身不会写入数据库。
- 界面上的按钮、确认框、状态和错误信息都是英文，这是正常设计；错误信息通常会包含操作名、表 ID、工作表、Excel 行号、ColumnID 和失败原因。
- `Insert` 遇到失败行会保留此前成功提交的行；`InsertAll` 遇到失败还会保留已完成的整表删除和此前成功的表。出现这类错误时，不要仅凭“重新执行一次”来修复数据，应先查看提示并核对数据库。

### Oracle 19c+ 专用后端

Oracle 连接固定使用 `driver: "oracle+oracledb"`，通过 python-oracledb **Thin 模式**连接 `host:port/service_name`；不需要安装 Oracle Instant Client、设置 TNS 或 Wallet。Oracle 账号需要目标对象的 `SELECT`，写入需要 `INSERT`，`Delete`/`InsertAll` 需要 `DELETE`；跨 owner 访问时填写 `tables.<id>.schema` 或 `table: "OWNER.TABLE"`，并授予直接对象权限（本期不通过 synonym 反射对象，不支持 DB Link）。

- **Fetch 全部用文本单元格。** Oracle 的数据值先由后端转为规范文本，并在赋值前把数据区域设为 Excel 文本格式 `@`；A 列序号仍是数字。因此 `NUMBER` 可保留 38 位以内的精度，不会因 Excel 的 15 位数值精度而丢失；文本数字不能直接用于 `SUM` 或数值排序，这是预期取舍。以 `=`、`+`、`-`、`@` 开头的数据库文本按文本写入，不会被当作公式。超过 Excel 单格 32767 字符的 `CLOB`/`NCLOB` 会在写表前报错，不会截断。
- **数值格式。** `NUMBER(10,2)` 这类带正 scale 的列按定义保留小数位（例如 `12.50`）；未约束的 `NUMBER` 和负 scale 写规范定点十进制文本，不使用科学计数法；整数写十进制整数；浮点写有限浮点文本，拒绝 `NaN`/`Infinity`。写回时直接解析为 `int` 或 `Decimal` 并做 precision/scale 校验，再绑定到 Oracle，不经过浮点数中转；带千分位、非有限数或超出列范围的值会在写库前报错。
- **日期与时间。** Oracle `DATE` 保留时分秒，写成 `YYYY-MM-DD HH:MM:SS`；`DATE` 列的输入不接受非零微秒，以免静默截断。`TIMESTAMP` 写成 `YYYY-MM-DD HH:MM:SS.ffffff`。普通 `DATE`/`TIMESTAMP` 输入除了 ISO 文本和 Excel 原生日期外，也接受 `YYYY/MM/DD`、`YYYY.MM.DD`（可带时间）的文本；为避免日月歧义，不接受 `DD/MM/YYYY`。`TIMESTAMP WITH TIME ZONE` 保留 offset，写入必须是带时区的值；`TIMESTAMP WITH LOCAL TIME ZONE` 使用 UTC 会话时区并展示为 UTC。Python 只有微秒精度，超过 6 位的小数秒输入会被拒绝，`TIMESTAMP(7–9)` 的第 7–9 位不在本版本保留。
- **字符串与空值。** 按 Oracle 字典中的 `CHAR_USED` 分别按字符数或 UTF-8 字节数校验 `VARCHAR2`/`CHAR` 等长度（数据库字符集建议 `AL32UTF8`）；`CHAR` 的尾随空格、前导零、换行和原文都原样保留。空单元格按 `NULL`，Oracle 的 `''` 也是 `NULL`；`NOT NULL` 列遇到空单元格仍会报错，空文本不会变成非空字符串。
- **对象、列和列名。** `ColumnID` 默认使用 Oracle 反射到的真实大小写名称（未加引号创建时通常为全大写）；手工模板写小写也可唯一匹配。带引号、仅大小写不同的多个列会在模糊匹配时报歧义。虚拟/计算列、`GENERATED ALWAYS AS IDENTITY` 列可以 Fetch 输出，但不能显式 Insert/InsertAll；需从表格块的 `ColumnID` 行移除后重试，或改用可写列 / `GENERATED BY DEFAULT`。同义词只检测并给出错误，请改为真实 `schema.table`。
- **类型限制。** 首期支持 `NUMBER`、`FLOAT/REAL/BINARY_FLOAT/BINARY_DOUBLE`、`DATE`、`TIMESTAMP`（含 TZ）、`VARCHAR2/NVARCHAR2/CHAR/NCHAR/CLOB/NCLOB/LONG`、原生 `JSON`、23ai 原生 `BOOLEAN`。`BLOB`、`RAW`、`ROWID/UROWID`、`BFILE`、`INTERVAL`、`VECTOR`、`XMLTYPE` 等不支持：未配置 `fetch.columns` 时，Fetch 默认输出全部**受支持**列，并在状态栏列出跳过的列；如果显式 `fetch.columns` 里包含不支持列或 Insert 碰到该列，则明确报错。19c 的 `NUMBER(1)` 仍按整数，不自动当作布尔；`CLOB` 长度超过 Excel 上限时不会静默截断。
- **比较与运行。** Oracle 后端使用 Oracle 自己的比较/排序语义，并在连接时固定 `NLS_COMP=BINARY`、`NLS_SORT=BINARY` 及 `TIME_ZONE='+00:00'`；`LIKE` 不额外添加 `ESCAPE` 子句。Fetch 不设行数上限，大表会一次性读入内存后再写 Excel，请只对可控大小的结果集使用。工作表条件生成的 `IN`/`NOT IN` 超过 Oracle 1000 项上限时会在执行前明确报错，暂不自动分段。
- **事务与混用。** Insert 每行一个事务；InsertAll 对每张表先提交整表删除、再逐行提交插入；Delete 的匹配删除在一个事务中完成。Oracle 不做 MySQL 的存储引擎检查。同一工作表内的多个表规则可以分别指向 MySQL 和 Oracle，`InsertAll` 按每张表的最终连接分发；表规则里的 `connection` 始终优先于工具栏 Data Source。

## 常见问题

**功能区里没有 Vega 选项卡。**  
在“文件 → 选项 → 加载项 → Excel 加载项 → 转到”中确认 `Vega` 已启用，然后完全退出并重开 Excel。也请检查 xlwings 加载项是否已启用。若 `addin\Vega.xlam` 不存在，请先执行“生成 Vega 加载项”的步骤。

**点击按钮提示无法启动 Python、找不到模块或找不到 xlwings。**  
xlwings 加载项使用的 Python 解释器必须指向本项目的 `.venv\Scripts\python.exe`。安装脚本只会在还没有用户配置时创建 `%USERPROFILE%\.xlwings\xlwings.conf`；如果已有配置，请在 xlwings 的 Python 解释器设置中改指这个路径，然后重启 Excel。也可以在 `%USERPROFILE%\.xlwings\xlwings.conf` 中设置 `INTERPRETER_WIN` 为该 Python 程序的绝对路径。

**提示找不到配置文件或环境变量。**  
确认 `config\vega.json` 存在，或 `VEGA_CONFIG` 指向了实际文件。修改环境变量后要完全退出并重新打开 Excel，新的 Excel 进程才能读到它。不要把包含密码的配置文件发给别人或提交到共享仓库。

**Data Source 下拉框为空，或没有刚添加的连接。**  
确认 `config\vega.json` 的 `connections` 是有效的 JSON、连接名不重复，然后完全退出并重新打开 Excel。下拉框在 Excel 启动时读取连接列表；如果保存的选择已从配置中删除，Vega 会回退到 `main` 或第一个连接。

**提示找不到表、字段未知或 ColumnID 不匹配。**  
确认数据库中存在该物理表（若配置了表级规则，则检查其中的 `table` 是否指对）。再检查 Excel 第 2 行的 ColumnID 是否与数据库字段名完全一致，第 2 行不能有空白或重复的 ColumnID。Vega 每次操作都从数据库读取最新表结构，数据库改名字段后也要同步改表格块。

**点击 InsertAll 提示无法显示确认框。**  
确认对话框需要 Python 的 `tkinter`。请换用带 Tcl/Tk 的官方 Windows Python 构建并重新准备运行环境；确认框出现之前不会执行任何数据库写入或删除。

**提示目标表不是事务表。**  
这是 MySQL 专用检查：将 MySQL 表改为 InnoDB 等支持事务的引擎。Oracle 后端不做这项检查。

**操作前需要先保存 Excel 吗？**  
不需要。Vega 读取和修改的是当前打开工作表中尚未保存的最新内容；但关闭工作簿时是否保存 Excel 的改动，仍由你决定。数据库中的删除和写入不能通过关闭工作簿撤销。
