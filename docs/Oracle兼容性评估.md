# Vega Oracle 19c+ 专用后端：架构方向与非语法问题说明

> 状态：已按本文方向实现；离线验证通过，并已对本地 Oracle 21c XE（XEPDB1）完成只读反射、Fetch 和时区绑定的疏通性验证；完整的写入与 19c 验收矩阵尚未执行。  
> 范围：本文记录 Oracle 专用后端的方向、除 SQL 语法以外的问题和验收要求；SQL 语法问题另行处理。  
> 依据：当前工作区源码、SQLAlchemy 2.1.10 的 Oracle 类型对象离线核对，以及 python-oracledb 3.4.2 对本地 Oracle 21c XE 的实测。
>
> **2026-12-20 修订：按“MySQL 与 Oracle 两套独立后端，按连接配置分发”的方向重写。旧版中“在同一套数据库代码里兼容 Oracle”的表述已作废。**
>
> **2026-12-20 实施更新：**下文第 1–7 节保留设计与问题背景；实施时确定的细节见[第 8 节](#8-实施时确定的事项)，代码落点、已知限制和验证范围见[第 9 节](#9-实施落点与验证状态)。

## 1. 已确认的方向

- **MySQL 和 Oracle 是两个独立后端，不追求一套数据库访问代码同时兼容两者。**
- 现有面向 MySQL 写的数据库代码继续只为 MySQL 服务；Oracle 的新需求不要求改动它，也不为它增加“Oracle 分支”。MySQL 后端是否另有自己的修复或改进，与 Oracle 后端无关。
- **重写一套 Oracle 专用代码。** Oracle 后端自己负责连接与引擎创建、SQL 生成、表结构反射、类型映射、值转换、写入与删除、事务处理以及相应的四个操作流程，不调用 MySQL 后端的 SQL 生成、类型映射或数据访问对象。
- MySQL 和 Oracle 的连接配置都写在 `vega.json` 的 `connections` 下，但使用**两种不同形式的配置**，以 `driver` 字段判别后端。执行 Fetch、Insert、InsertAll、Delete 时，根据当前解析出的连接配置自动选择对应的后端代码。
- 共享部分只保留与数据库无关的能力：配置外壳、Excel 表格块解析、Excel 读写与样式、UI/状态提示、命令入口和分发。共享层不写数据库方言判断。
- Oracle 后端的 Fetch 数据值全部用文本单元格展示；Insert 等写入操作按 Oracle 实时反射到的字段类型解析和转换文本。这些属于 Oracle 后端的行为，不是对 MySQL 后端的要求。

建议的调用关系：

```text
VBA 按钮
  -> vega.commands（入口）
  -> 读取 vega.json，确定本次操作的连接
  -> 根据连接配置（driver）选择后端
       ├─ MySQL 后端：现有 MySQL 专用实现
       └─ Oracle 后端：新增的 Oracle 专用实现
  -> 后端自己的四个操作实现
  -> 共享的 Excel / UI 能力
```

## 2. 连接配置与分发

### 2.1 两种连接配置形式

两种配置都位于 `vega.json` 的 `connections` 映射中，可以同时存在，并使用普通的连接名区分。`tables` 中的表规则仍通过 `connection` 指向其中一个连接名。

MySQL 连接保持现有形式，例如：

```json
{
  "connections": {
    "mysql_main": {
      "driver": "mysql+pymysql",
      "host": "127.0.0.1",
      "port": 3306,
      "database": "your_database",
      "user": "your_user",
      "password": "${VEGA_MYSQL_PASSWORD}",
      "charset": "utf8mb4",
      "pool_pre_ping": true,
      "pool_recycle": 1800,
      "echo": false
    }
  }
}
```

Oracle 连接使用另一种形式：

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

### CFG-01（P0）连接配置需要按后端分成两种类型

- 配置加载后应得到两种明确的连接对象，而不是一个只装着通用 SQLAlchemy URL 的对象。
- MySQL 形式继续使用 `database`、`charset`（强制 `utf8mb4`）等现有字段；默认端口 3306。
- Oracle 形式使用 `service_name`，不使用 `database` / `charset`；端口可省略，默认 1521。TNS、SID、Wallet 不作为默认接入方式，用户按“主机 + 端口 + 服务名 + 用户名 + 密码”填写。
- Oracle 的密码支持现有的 `${环境变量}` 展开方式；结构化字段可以避免把密码写进 URL，也避免 URL 编码问题。
- 连接池参数 `pool_pre_ping`、`pool_recycle`、`echo` 是否两边都支持、默认值是否一致，需要在实现前对齐；至少不要出现 Oracle 配置里写了却被忽略的字段。
- Oracle 的 service name 与表所属的 schema/owner 是两个概念：`service_name` 在连接里，schema 仍由表规则的 `schema` 或 `schema.table` 指定。19c 多租户环境下 `service_name` 通常填 PDB 的服务名，不是 CDB 的 SID。
- `driver` 作为后端判别字段：只接受 `mysql+pymysql`（MySQL 后端）和 `oracle+oracledb`（Oracle 后端）两个明确值，其他值在配置加载阶段报错。**待确认：**现有通用 `url` 字段是否继续支持；若保留，必须明确它属于哪个后端，不能让分发逻辑猜。
- 校验应在加载配置时完成：Oracle 缺 `service_name`、把服务名放进 `database`、填了 MySQL 专属的 `charset`、同时混用两种形式的字段、未知 `driver`，都应给出明确的配置错误。

### CFG-02（P0）分发必须在解析出最终连接之后进行

- 每个操作先确定最终使用的连接名，再按该连接的配置选择后端。不能用“下拉框当前是第几个连接”直接推导数据库种类，因为表规则里的 `connection` 可以覆盖下拉框选择。
- Fetch、Insert、Delete 都是单表操作：最终表规则确定连接，连接确定后端，然后调用该后端的实现。
- InsertAll 会处理当前工作表里的多个表，而不同表规则可以固定到不同连接；因此一次 InsertAll 理论上可能同时遇到 MySQL 表和 Oracle 表。
  - 推荐按“每张表最终解析出的连接”逐表分发；
  - 或者明确规定 InsertAll 只能处理同一后端的表，预检时直接拒绝混用；
  - 无论选哪种，**都不能只按工具栏当前选中的数据源分发一次，然后把另一后端的表交给错误的后端处理**。
- 表 ID 未命中 `tables` 配置时沿用现有规则：使用当前 Data Source 的连接，表 ID 即物理表名。Oracle 后端也要遵守这套表解析规则。
- 分发应集中在命令入口或一个后端注册/选择层：按连接配置返回对应的后端实现。不要在 MySQL 的 SQL 生成、类型转换或操作模块内部写 `if oracle` 分支。

### CFG-03（P0）独立后端的代码边界

现有 `vega.commands._execute()` 固定导入并创建一个通用 `DatabaseService`，`vega.operations.*` 直接调用它。按新方向需要拆开，至少保证下面这些归后端所有：

| 职责 | MySQL 后端 | Oracle 后端 |
|---|---|---|
| 连接配置类型、URL/连接参数构造、引擎创建 | 保留现有实现 | 新增 Oracle 实现 |
| SQL 文本生成与执行 | 保留现有实现，只为 MySQL 服务 | 全部新写，只面向 Oracle |
| 表/列/主键/注释反射 | 现有 MySQL 实现 | Oracle 专用反射实现 |
| 字段类型映射与值转换 | 现有实现 | Oracle 专用实现，见第 3、4 节 |
| Fetch/Insert/InsertAll/Delete 流程 | 现有 MySQL 流程 | Oracle 专用流程（可复用与数据库无关的 Excel/UI 部分） |
| 事务处理 | 现有实现 | Oracle 自己处理；不再做 MySQL 存储引擎检查 |

- 共享的 `ExcelGateway`、表格块解析、状态/错误界面等不应知道数据库方言；但 Excel 写入值的选择（Oracle 全文本、MySQL 现有原生显示）必须由后端或明确的后端参数决定。
- Oracle 后端不要直接调用当前 `vega/database.py` 的 `_database_column_type()`、`_where_sql()` 或 MySQL 后端类型。后者继续归 MySQL；下面对当前共享映射的分析只用于说明“为什么不能直接复用”。
- 所有四个操作都要接入分发，不能只分 Fetch；每个后端内部可以共享自己的私有辅助函数，但两个后端之间不相互调用业务实现。
- 错误信息仍需保持现有的行号、表 ID、工作表、ColumnID、连接名等上下文；操作结果和确认框仍通过共享 UI 显示。

### CFG-04（P0）驱动、依赖和发行包

- 需要新增 `oracledb` 依赖，并在 Oracle 后端使用 `oracle+oracledb` 方言。python-oracledb 的 Thin 模式支持 Oracle Database 12.1 及以后，覆盖 19c+，不需要 Thick 模式和 Instant Client。
- 确认 `oracledb` 的 wheel 覆盖项目支持的 Python 3.10–3.13 与 Windows x64。`pyproject.toml` 的描述、关键字目前仍写 MySQL，也需要同步。
- `scripts/python/package_release.py` 的 `RUNTIME_ROOT_DISTRIBUTIONS` 目前只列了 `SQLAlchemy`、`PyMySQL`、`xlwings`、`pywin32`，需要加入 `oracledb` 及其运行时依赖。
- 同一文件里的两个运行时自检（`$probeCode` 及另一处 import 列表）都显式导入 MySQL 驱动，需要加入 Oracle 驱动导入验证，并确认没有把 MySQL 专用依赖当作 Oracle 后端的运行前提。
- 发行版 ZIP 和随包说明已按本节修改重新生成，当前 1.0.0 发行包为 `dist/vega-1.0.0-win-x64.zip`，详见第 9 节。

### CFG-05（P1）schema、owner 与元数据权限

- 访问其他 owner 的表需要相应对象权限；Oracle 后端按表规则的 `schema` / `schema.table` 限定对象。未配置 schema 时使用登录用户的当前 schema。
- 最小权限账号：Fetch 需要 `SELECT`，Insert 需要 `INSERT`，Delete/InsertAll 需要 `DELETE`。InsertAll 的整表删除也属于 `DELETE`。
- 表注释、列注释、主键由 Oracle 后端的反射读取。要确认真实账号能看到目标对象及其元数据；读取主键失败会直接影响 Delete 的默认单主键条件。
- Oracle 后端必须采用自己的反射实现与查询，不复用 MySQL 后端的数据字典查询。

## 3. Oracle 后端的类型映射

### 3.1 为什么不能直接套用现有映射

当前 `vega/database.py` 的 `_database_column_type()` 是按 SQLAlchemy 通用类型写的，原设计面向 MySQL。SQLAlchemy 的 Oracle 方言类型有特殊继承关系，直接复用的离线核对结果如下（SQLAlchemy 2.1.10，仅构造类型对象调用函数，未连接数据库）：

| Oracle 类型（SQLAlchemy 类型） | 直接复用现有映射的结果 | Oracle 后端应采用的处理 |
|---|---|---|
| `NUMBER(p,s)`，`s > 0` | `integer`（错误） | `decimal`，保留 precision / scale |
| `NUMBER(p,0)`、`INTEGER` | `integer` | 整数；注意超过 15 位数字的展示与回写 |
| `NUMBER`（未指定精度/小数位） | `integer`（不合适） | `Decimal`，不设固定精度上限 |
| `NUMBER(p,s)`，负 `s` | `integer`（错误） | 明确支持为 Decimal 规则，或明确拒绝；不能当普通整数 |
| `FLOAT`、`REAL`、`DOUBLE PRECISION`、`BINARY_FLOAT`、`BINARY_DOUBLE` | `float` | 可用，但需说明二进制浮点/精度限制 |
| `DATE` | `datetime` | 正确：Oracle DATE 带时分秒，按 datetime 处理 |
| `TIMESTAMP(n)` | `datetime` | 可用；处理小数秒精度 |
| `TIMESTAMP WITH TIME ZONE`、`TIMESTAMP WITH LOCAL TIME ZONE` | `datetime` | 需要专门时区策略 |
| `VARCHAR2`、`NVARCHAR2`、`CHAR`、`NCHAR` | `string`（带 length） | 可用；处理字符/字节长度语义 |
| `CLOB`、`NCLOB`、`LONG` | `string` | 可用，但受 Excel 单元格 32767 字符限制 |
| Oracle `JSON`（21c+ 原生类型） | `string` | 需要确认驱动的返回形态与序列化规则 |
| `BOOLEAN` | `boolean` | 仅 23ai 原生 SQL BOOLEAN；19c 常以 `NUMBER(1)` 表示，会被当成整数 |
| `BLOB`、`RAW`、`ROWID`/`UROWID`、`BFILE`、`INTERVAL`、`VECTOR` 等 | 不支持，抛 `DatabaseError` | 由 Oracle 后端决定支持或跳过，见 TYP-05 |

如果 Oracle 后端从零实现，这一节就是它必须覆盖的映射清单，尤其不要把 `NUMBER` 一律当整数。

### TYP-01（P0）`NUMBER` 必须按 scale 分类

- `scale == 0`（包括 `INTEGER`、`NUMBER(p,0)`）→ 整数。
- `scale > 0` → `decimal`，保留 `precision`、`scale`。
- 精度或小数位未指定 → `Decimal`，不套用固定上限。
- 负 scale → 先确认业务是否存在；要么按 `Decimal` 规则支持，要么在反射时给出明确的“不支持”错误，不能静默当成整数。
- 不能依赖“通用类型 isinstance 的顺序”来决定分类；应使用 Oracle 后端自己的类型识别规则，并用真实 19c 元数据测试。

### TYP-02（P0）数值精度与转换

- 不要把 `NUMBER` 经过 Python `float`。`NUMBER` 最多 38 位十进制有效数字，Excel 数值只有约 15 位有效数字。
- Fetch 侧：把 `int` / `Decimal` 直接格式化为不带千分位、不带科学计数法的规范十进制字符串，再写入文本单元格。
- Insert 侧：规范文本解析为 `int` 或 `Decimal`，以有类型的参数绑定给 Oracle；不要依赖 Oracle 隐式字符串转换，也不要经 `float` 中转。
- `FLOAT`、`BINARY_FLOAT`、`BINARY_DOUBLE` 可以用 `float`，但要接受二进制浮点的精度限制。Oracle 的 `FLOAT(p)` 实际基于 NUMBER 的十进制精度，若业务要求精确值，应使用 `NUMBER` 并使用 `Decimal`。
- `Decimal` 写回时要验证 precision/scale 边界；负 scale 的校验不能沿用只适用于非负 scale 的算法。

### TYP-03（P1）日期、时间与时间戳

- Oracle `DATE` 带时分秒，必须映射为 `datetime` 并保留时间；不能把它当纯日期，也不能在展示/写回时截掉时间。
- `TIMESTAMP(n)`：`n` 最大为 9（纳秒），python-oracledb 返回的 Python `datetime` 只能精确到微秒（6 位）。若业务依赖第 7–9 位小数，需用数据库侧 `TO_CHAR` 等方式作为文本读取，或明确接受精度限制。
- `TIMESTAMP WITH TIME ZONE`：驱动可能返回带 `tzinfo` 的 `datetime`。Oracle 后端需要明确写入策略：拒绝、转 UTC，或按规范文本保留偏移量；不能默认当普通无时区时间处理。
- `TIMESTAMP WITH LOCAL TIME ZONE`：Oracle 会按会话时区归一化/返回；需明确连接会话时区，并保证 Fetch 展示和写回使用一致规则。
- 带时区值经过 Python 往返后可能只保留偏移量，原始时区区域名不一定能保留。
- 超出 Python `datetime` 可表示范围的极端日期（如公元前日期）没有现成转换路径，应视为不支持或单独处理。

### TYP-04（P1）字符串长度、字符集与 CLOB

- `VARCHAR2(n)`、`CHAR(n)` 的长度可能是字符数，也可能是字节数（由 Oracle 的 `CHAR_USED` / `CHAR_LENGTH` 和 `NLS_LENGTH_SEMANTICS` 决定）。Oracle 后端需要按真实语义校验，不能只按 Python 字符长度判断。
- 按字节计长的列上，中文、日文、emoji 等可能满足 `len(str) <= n` 却被 Oracle 以 `ORA-12899` 拒绝。数据库报错是最终裁决，但前置校验应尽量准确。
- 数据库字符集应为 `AL32UTF8`（或满足需求的 Unicode 字符集）；`NVARCHAR2` / `NCLOB` 还要考虑国家字符集。
- `CHAR(n)` 会补空格；Fetch 得到的值可能带尾部空格，比较时 Oracle 也采用 blank-padded 语义。展示时不要未经说明就裁掉，写回时也要按原值处理。
- `CLOB`、`NCLOB`、`LONG` 归为字符串后，受 Excel 单元格最多 32767 字符的硬限制。需要在 Fetch 前决定超长时是报错、排除该列还是另做导出；不要静默截断。写回超长文本时还要区分 `VARCHAR2` 的 4000 字节限制和 CLOB 绑定。

### TYP-05（P1）不支持类型与 LOB / 二进制的处理策略

- 当前通用映射遇到任何未识别列都会让整张表不可用；Oracle 后端必须明确自己的策略：
  1. 未被 Excel 块引用、也未被 Fetch 输出的不支持列可以忽略，只有实际使用该列时才报错（推荐）；
  2. 或明确声明包含不支持列的表完全不可用。
- `BLOB`、`RAW`、`ROWID`、`BFILE`、`INTERVAL`、`VECTOR` 等首期建议明确列为不支持。
- 如果后续要支持二进制类型，要确定展示格式（十六进制/Base64）以及 Excel 文本长度上限；不要把它们按普通 UTF-8 文本处理。
- 表默认 Fetch 会输出全部列；只要表里存在不支持列，默认 Fetch 就会碰到它，因此“忽略未使用列”与“默认输出全部列”的交互要在设计里写清。

### TYP-06（P1）布尔值与 JSON

- Oracle 19c 没有 SQL 层的原生 `BOOLEAN` 列，常用 `NUMBER(1)` 存 0/1；Oracle 后端把它按整数处理，不要自动猜测任意 0/1 列为布尔值。23ai 原生 `BOOLEAN` 可以单独映射为布尔类型。
- Oracle 21c+ 原生 `JSON` 列需要确认真实驱动返回的是 `str` 还是已解析对象，再决定规范文本与写回解析；19c 上用 `VARCHAR2` / `CLOB` 加 `IS JSON` 约束的 JSON 文本按普通字符串处理。
- `LONG` 虽然可归为 string，但属于遗留类型，建议只做兼容展示，不把它作为重点支持对象。

## 4. Oracle 后端的全文本 Fetch 与写回

### TXT-01（P0）Oracle Fetch 的数据值全部用文本单元格

- 该要求只针对 Oracle 后端；MySQL 后端继续使用现有显示方式，不因 Oracle 的文本展示要求而改变。
- Oracle Fetch 写出的所有数据值（B 列起的数据列；A 列序号仍保持数字）都先转成规范字符串，再把对应区域设置成文本格式 `@`。
- 必须同时做两件事：**先把值本身转成 Python `str`**，并**在赋值前把单元格 `number_format` 设为 `@`**。只设置格式而写入原生数值/日期，不能让大数或日期保持精确文本。
- 当前共享 Excel 写入代码只对 `string` 类型列设置 `@`，其他列使用数字/日期格式并写原生值。Oracle 后端需要有自己的 Fetch 写入/格式设置路径，或由后端明确告诉 Excel 层“全部文本”。
- 赋值前设置文本格式也能防止以 `=`、`+`、`-`、`@` 开头的文本被 Excel 解释为公式；Oracle 后端必须保留这个顺序并测试。
- 不要在写入后才改格式，也不要依赖“先把数字存进 Excel 再改文本格式”来恢复精度，已经丢失的位数无法恢复。

### TXT-02（P0）每种 Oracle 类型的规范文本格式

Fetch 输出和 Insert 解析必须使用同一套规则。格式尚未最终确定，建议如下：

| Oracle 类型 | Fetch 写入 Excel 的规范文本（建议） | Insert 解析成 |
|---|---|---|
| `NUMBER(p,s)` | 无千分位、无科学计数法的十进制文本；按列定义保留 `s` 位小数 | `int`（scale=0）或 `Decimal` |
| `NUMBER`（未约束）、负 scale | 定点十进制文本 | `Decimal` |
| `FLOAT`、`BINARY_FLOAT`、`BINARY_DOUBLE` | 能往返的十进制文本（拒绝 `nan` / `inf`） | `float` |
| `DATE` | `YYYY-MM-DD HH24:MI:SS` | `datetime` |
| `TIMESTAMP(n)` | ISO 时间戳，保留小数秒（最多到驱动支持的 6 位） | `datetime` |
| `TIMESTAMP WITH TIME ZONE` | 带偏移量的 ISO 8601 文本（待定时区策略） | 带时区的 `datetime` |
| `VARCHAR2`、`NVARCHAR2`、`CHAR`、`NCHAR`、`CLOB`、`NCLOB` | 原文，不做裁剪 | `str` |
| `BOOLEAN`（如有） | `true` / `false` 或约定的 `1` / `0` | `bool` |

- Oracle 后端的 Insert / InsertAll / Delete 在读取工作表值时必须使用同一套转换规则；Delete 的工作表条件也读取文本单元格，不能假设那里一定是数字或日期。
- 值转换失败的错误要包含 Excel 行号、ColumnID、期望类型和实际文本，并且在任何数据库写入前失败。现有 `ValueConversionError` 及按行列报错的做法可以参考复用。
- 对数值文本不接受含混的千分位或区域化格式；是否接受 `0`、`12.300`、`1E+3`、`+12` 等写法要先定规则，但必须保证规范输出能无歧义解析回原值。
- NULL 在 Excel 中显示为空单元格；用户清空单元格再写回即为 `NULL`。Oracle 中空字符串本身就是 `NULL`，不需要也不能区分。
- **待确认：** Insert 是否只接受规范文本，还是同时接受 Excel 原生数字/日期。建议同时接受原生类型，但最终仍按数据库字段类型严格校验并转换成强类型值。

### TXT-03（P1）全文本展示的影响

- 文本数字不能直接用于 Excel 的 `SUM`、数值排序、图表等；按文本排序时 `"10"` 会排在 `"2"` 前面。需要在 Oracle 使用说明中写明这是预期取舍。
- 文本单元格最多 32767 个字符，工作表最多 1,048,576 行；超长 CLOB 和大量结果的处理见 TYP-04、SEM-03。
- 前导零、末尾空格、换行等要尽量原样保留；验收时验证 Fetch 写入、用户编辑、再写回的往返。
- 文本中被用户手工改坏后要能明确报错，不能静默转换或交给 Oracle 隐式处理。

## 5. Oracle 的标识符、大小写与元数据

### ID-01（P0）Oracle 列名默认大写

- Oracle 未加引号创建的表名、列名在数据字典中为大写。Fetch 把真实列名写入 `ColumnID` 行，因此“Fetch 后再 Insert”通常能对上。
- 但手工模板、既有工作表、`fetch.columns`、`delete_condition.column_id` 若写小写，按现有 ColumnID 精确匹配会报未知列。Oracle 后端应决定是否做不区分大小写的列名匹配（与表名现有做法类似）。
- 若确实存在仅大小写不同的两个列（带引号创建），必须报歧义，不能任选其一。
- 表名查找原本已有大小写兜底；Oracle 后端保留这一友好行为，同时 SQL 中使用的对象名必须是 Oracle 真实名称。

### ID-02（P1）带引号的全小写对象名

- 正常未加引号创建的对象在数据字典里是大写，SQL 中用大写或未加引号的小写都可寻址。
- 如果对象是 `CREATE TABLE "orders"` 这样刻意用双引号创建的全小写名称，Oracle 会严格区分大小写，而 SQLAlchemy 的标识符引用器对“全小写、只含合法字符”的名字可能不加双引号，解析成 `ORDERS` 后就找不到。
- 首期可在 Oracle 文档中声明不支持刻意全小写的 quoted 对象；或由 Oracle 后端始终按真实字典名称加引号。混合大小写或含特殊字符的名称通常需加引号，风险较小。

### ID-03（P1）同义词、视图与 DB Link

- Oracle 应用 schema 经常用 synonym 屏蔽对象所有者。是否支持“只有同义词可见”的情况需要决定：
  - 支持：Oracle 后端的反射必须能解析 synonym（SQLAlchemy Oracle 方言有 `oracle_resolve_synonyms` 之类的 inspector 选项，但当前调用没有启用；需在目标 SQLAlchemy 版本验证表、列、主键、注释、通用视图的反射）。
  - 不支持：文档明确要求 `schema.table` 指向真实对象 owner，并授予直接对象权限。
- 普通视图可按表读取（受查询与权限限制），但经视图写入需要视图可更新及相应触发器/权限；不要把视图与物理表的写入语义混为一谈，应单独验证或声明限制。
- DB Link（`table@link`）不在本期范围；两段式 `schema.table` 配置不解析 `@` 形式，应明确不支持。

### ID-04（P1）元数据与最小权限

- 注释、主键等元数据由 Oracle 专用反射读取。Oracle 中应确认账号对 `ALL_TAB_COLS` / `ALL_CONSTRAINTS` 等数据字典视图的可见性（默认账号通常可查询，但对象本身必须可见/有权限）。
- 表注释/列注释读取失败时是降级为空还是让 Fetch 失败，要由 Oracle 后端明确；当前 MySQL 实现的注释读取有部分兜底，但 `fetch_table_metadata()` 只捕获 `NotImplementedError`，不能照搬这个行为。
- Delete 默认只使用单列主键生成工作表条件；如果 Oracle 反射没有拿到主键，Delete 会拒绝执行。账号权限、同义词、视图都可能导致反射结果不同，要纳入验收。

## 6. Oracle 数据语义与运行行为

### SEM-01（P1）空字符串即 NULL

- Oracle 中 `''` 与 `NULL` 等价。Vega 的空单元格按 `NULL` 处理，方向一致。
- `NOT NULL` 列遇空单元格仍会报错；用户填写空文本在 Oracle 中也不会变成非空空字符串。Oracle 使用说明需要写明。

### SEM-02（P1）比较、排序和 LIKE 采用 Oracle 自身语义

- 这是 Oracle 后端，不需要复刻 MySQL 的大小写不敏感比较或排序规则；应按 Oracle 默认语义工作，并在 Oracle 文档里说明。
- Oracle 默认区分文本大小写；`CHAR` 比较会补齐空格再比较；`ORDER BY` 的可空列默认 NULL 位置与 MySQL 相反（升序 NULL 在后）。按主键的默认排序不受影响。
- `LIKE` 的反斜杠转义默认不是 Oracle 的隐式规则；Vega 当前没有生成 `ESCAPE` 子句。Oracle 后端是否支持显式转义、以及 `like` / `not_like` 在 Oracle 下的写法，需要按 Oracle 语义定案并测试。
- `NLS_COMP`、`NLS_SORT`、`NLS_LANGUAGE` 等会话参数会影响比较排序和错误文本；Oracle 后端应明确是否在连接时固定会话参数，不能让同一份规则随客户端环境影响结果。

### SEM-03（P1）Oracle Fetch 不设行数上限的运维风险

- 当前已决定删除 `LIMIT`；Oracle Fetch 会取匹配的全部行，并在 Python 内存中形成完整结果后再写 Excel。大表可能造成内存峰值、长查询和 Excel 长时间无响应。
- Excel 的 1,048,576 行检查仍应在写入前做，但它发生在取完并转换完数据之后，不能保护数据库与 Python 内存。应在 Oracle 使用说明和运维注意事项中写明只对可控大小的结果集使用 Fetch。
- 不要为 Oracle 偷加回 MySQL 语法的 `LIMIT`；Oracle 后端如果将来要限制行数，必须用 Oracle 自己的分页语法，并且是明确的新需求。

### SEM-04（已接受）按工作表列 Delete 的 IN 列表 1000 项上限

- Oracle 19c/21c 单个 IN 列表上限为 1000 项，超过会报 `ORA-01795`。当前约定目标表足够小，暂不处理分段。
- 如果以后放宽前提，Oracle 后端需要在自己的 SQL 生成里拆分多段 `IN (...) OR IN (...)`（或采用其他 Oracle 方案）。这是 Oracle 后端的实现责任，不是 MySQL 后端的问题。

### SEM-05（P1）虚拟列、标识列、默认值与触发器

- Oracle 虚拟列（`GENERATED ALWAYS AS (...)` 计算列）可能被反射进列清单；Fetch 默认会输出它，但 Insert/InsertAll 若把它当普通列显式写入会失败（如 `ORA-54013`）。Oracle 后端的反射要识别 `computed` 信息，并在写入列解析时排除或报明确错误。
- Oracle 12c+ 的 `GENERATED ALWAYS AS IDENTITY` 不允许显式插入；`GENERATED BY DEFAULT AS IDENTITY` 允许。Fetch 会输出标识列值，直接回写前者会失败（如 `ORA-32795`）。建议 Oracle 后端识别 `identity` 信息，将不可写列排除或提示用户移除该列。
- 各列的默认值、序列、触发器由数据库负责；Vega 不把数据库生成的主键/默认值回填 Excel。触发器可能修改值或产生附带影响，Oracle 场景更常见，需要在文档里提醒。
- Oracle 后端自己的事务实现必须保持现有操作语义：
  - Insert：每行一个事务，失败行回滚，之前成功的行保留；
  - InsertAll：先提交整表删除，再逐行提交插入；失败不回滚已删除的表或已插入的行；
  - Delete：匹配行的删除在同一事务中完成，失败全部回滚；
  - Oracle 所有表都支持事务，不需要 MySQL 的存储引擎检查，也不应调用 MySQL 的这项检查。

## 7. 验收与测试建议

以下是最低验收矩阵，主要在 Oracle 19c 本机 TCP 服务名连接下执行，并同时做 MySQL 回归。目前已对本地 Oracle 21c XE 完成只读反射/ Fetch /时区绑定疏通，但本节的写入、权限、完整类型矩阵和 Excel 验收仍待完成：

1. **配置与分发**：
   - 同一份 `vega.json` 同时含 MySQL、Oracle 两种连接配置，Data Source 下拉框都能切换；
   - Fetch、Insert、InsertAll、Delete 中每个按钮都按最终解析出的连接选到正确后端；
   - 表规则用 `connection` 固定到另一种后端时仍调用正确实现；
   - InsertAll 跨两种后端时的行为符合最终决定（逐表分发或预检拒绝）；
   - Oracle 缺 `service_name`、误填 `database`、未知 `driver`、混用字段时在加载配置阶段给出明确错误。
2. **驱动与连接**：Thin 模式无需 Instant Client；正确/错误密码、服务名不存在、端口错误、服务未启动时的错误信息；`pool_pre_ping` 断线重连；环境变量密码含特殊字符。
3. **四操作基本路径（Oracle 后端）**：Fetch、Insert、InsertAll、Delete 各自跑通；InsertAll 的确认框和逐表替换；Delete 的固定条件与工作表条件两条路径。
4. **类型**：`NUMBER(10,0)`、`NUMBER(10,2)`、`NUMBER(38,6)`、未约束 `NUMBER`、负 scale、`FLOAT`、`BINARY_FLOAT`、`BINARY_DOUBLE`、`DATE`（带时间）、`TIMESTAMP(6)`、`TIMESTAMP(9)`、`TIMESTAMP WITH TIME ZONE`、`TIMESTAMP WITH LOCAL TIME ZONE`、`VARCHAR2`/`NVARCHAR2`/`CHAR`、`CLOB`、`BLOB`、`RAW`、`INTERVAL`。
5. **文本往返**：Fetch 后所有 Oracle 数据单元格是真正的文本（前导零、16 位以上数字、定点小数、日期时间、NULL、中文/日文/emoji）；不改内容直接 Insert/InsertAll 能往返；不规范文本得到行、列、类型明确的报错且不写入数据库；以 `=`、`+`、`-`、`@` 开头的文本不被当成公式；超过 32767 字符的 CLOB 和超工作表行数情况有明确处理。
6. **标识符与权限**：全大写列名、手工小写 ColumnID、`schema.table`、跨 schema 授权、只有同义词可见的对象、保留字列名、全小写 quoted 对象；最小权限账号下的注释/主键反射。
7. **特殊列**：虚拟列、`GENERATED ALWAYS` / `GENERATED BY DEFAULT` 标识列、默认值、触发器；验证 Oracle 后端的列处理和错误提示。
8. **语义**：Oracle 下大小写敏感的 `LIKE`、可空列 `ORDER BY`、`CHAR` 尾部空格、Oracle 的 `'' IS NULL`；与 Oracle 使用说明一致。
9. **MySQL 回归**：加入 Oracle 后端后，MySQL 的四个操作、显示格式、事务行为、MySQL 连接配置和存储引擎检查保持原样；MySQL 代码里没有因 Oracle 引入的方言分支。
10. **发行包**：重新打包的 ZIP 在未安装 Oracle Client 的 Windows 机器上安装并运行；运行时包含 `oracledb`（已决定为必装 Python 包，不需要 Oracle 服务器或 Client）。同时验证只配置 MySQL 时仍能正常启动、加载配置并使用 MySQL 后端。

## 8. 实施时确定的事项

- [x] **`url`**：MySQL 保留现有 `url` 形式，但只接受 `mysql+pymysql`；Oracle 完全不接受 `url`，必须使用结构化字段和 `driver: "oracle+oracledb"`。同一连接混用两种形式的字段会在加载配置时报错。
- [x] **驱动依赖**：`oracledb>=2.0,<4.0` 是必装依赖（不配置 Oracle 也会安装，但不需要 Oracle 服务器或 Instant Client）。发行包运行依赖和两处隔离导入自检都已加入 `oracledb`。
- [x] **后端边界**：配置层有 `MySQLConnectionDefinition` / `OracleConnectionDefinition`；`vega/backends/registry.py` 按最终连接分发；MySQL 由 `MySQLBackend` 适配现有 `vega.database.DatabaseService`，Oracle 实体在 `vega/backends/oracle.py`；四个操作只编排并调用后端接口。Fetch 的“全部文本”由后端的 `fetch_as_text` 和 `ExcelGateway.apply_fetch(..., all_text=True)` 明确控制。
- [x] **InsertAll 混用**：选择**逐表分发**。预检查、计数、整表删除和逐行插入都使用该表最终解析出的连接对应的后端，因此同一工作表可以同时含 MySQL 表和 Oracle 表。
- [x] **列名大小写**：Oracle 反射保留数据字典中的真实名称；精确匹配优先，否则做不区分大小写匹配。只有大小写不同的多个列在模糊匹配时报告歧义，不会任选其一。
- [x] **类型范围**：支持 `NUMBER`（包括未约束和负 scale）、`FLOAT/REAL/BINARY_FLOAT/BINARY_DOUBLE`、`DATE`、`TIMESTAMP`（含时区类型）、`VARCHAR2/NVARCHAR2/CHAR/NCHAR/CLOB/NCLOB/LONG`、原生 `JSON`、23ai 原生 `BOOLEAN`。`BLOB/RAW/ROWID/UROWID/BFILE/INTERVAL/VECTOR/XMLTYPE` 等标记为不支持；未使用时可以正常操作其他列。**未配置 `fetch.columns` 时，Fetch 默认输出全部受支持列并跳过不支持列（状态栏会列出跳过项）**；显式 `fetch.columns` 包含不支持列、或 Insert 写入该列时明确报错。
- [x] **全文本格式**：所有 Oracle Fetch 数据值都是 Python `str`，并在赋值前把对应区域设为 `@`；A 列序号仍为数字。整数写不带符号和分隔符的十进制；正 scale 的 `NUMBER` 补足到列定义的小数位，未约束/负 scale 写规范定点文本；浮点用可往返的 `repr(float)`；`DATE` 写 `YYYY-MM-DD HH:MM:SS`；无时区 `TIMESTAMP` 写 `YYYY-MM-DD HH:MM:SS.ffffff`（固定 6 位小数秒）；有 offset 的时区时间戳保留 offset；布尔写小写 `true` / `false`。超过 Excel 32767 字符上限的文本在写工作表前报错，不截断。
- [x] **时区**：`TIMESTAMP WITH TIME ZONE` 保留并展示 offset，写入要求带时区的值。实测 python-oracledb 3.4.2 会把带时区 `datetime` 按墙上时间当作会话时区绑定、并返回不带 tzinfo 的时间，因此 Fetch 用 `TO_CHAR(..., 'YYYY-MM-DD"T"HH24:MI:SS.FF6TZH:TZM')` 取带 offset 的文本，写回及条件比较用 `TO_TIMESTAMP_TZ(:bind, 'YYYY-MM-DD HH24:MI:SS.FF6TZH:TZM')` 显式转换。`TIMESTAMP WITH LOCAL TIME ZONE` 在会话时区 UTC 下归一化，Fetch 展示 UTC 并带 `+00:00`，写入时带时区值转换为 UTC。无时区 `DATE` 不接受带时区值，且拒绝非零微秒以免静默截掉秒以下部分。Python 的 `datetime` 只有微秒精度，Fetch 最多保留 6 位小数秒；输入超过 6 位小数秒会明确拒绝。`TIMESTAMP(7–9)` 第 7–9 位由驱动/ Python 类型限制，不在本版本中保留。
- [x] **Insert 输入**：同时接受 Oracle Fetch 的规范文本和 Excel 原生数字/日期。`NUMBER`/整数文本拒绝千分位、指数形式和非数字字符；`FLOAT` 允许有限指数形式；普通 `DATE`/`TIMESTAMP` 除 ISO 文本外也接受 `YYYY/MM/DD`、`YYYY.MM.DD`（可带时间），不接受有日月歧义的 `DD/MM/YYYY`；所有转换在调用数据库前完成，错误保留 Excel 行号、ColumnID、期望类型和实际值。空单元格按 `NULL`，Oracle 的 `''` 也按 `NULL`。
- [x] **对象范围**：同义词反射本期不支持；检测到只存在同义词时给出针对性的错误，要求填写真实 owner 的 `schema.table` 并授予直接对象权限。普通视图和物化视图可被反射读取，视图能否写入仍由 Oracle 的视图可更新性、触发器和权限决定；DB Link 不支持。
- [x] **会话语义**：连接时为每个池连接设置 `TIME_ZONE='+00:00'`、`NLS_COMP='BINARY'`、`NLS_SORT='BINARY'`，所以文本比较/排序不随客户端环境变化；`LIKE` 使用 Oracle 自身语义，不添加 `ESCAPE` 子句。`CHAR` 的补空格值原样保留，`'' IS NULL` 按 Oracle 规则。
- [x] **已接受风险**：Fetch 不设行数上限；工作表条件生成的 `IN`/`NOT IN` 列表超过 1000 项时，Oracle 后端会在执行前给出明确错误，暂不自动分段。面向 Oracle 用户的说明已包含这两项限制。

## 9. 实施落点与验证状态

- 配置与分发：`vega/config.py`、`vega/backends/base.py`、`vega/backends/registry.py`、`vega/backends/mysql.py`、`vega/backends/oracle.py`。
- 四个操作：`vega/operations/fetch.py`、`insert.py`、`insert_all.py`、`delete.py`；共享上下文在 `vega/context.py`，命令入口在 `vega/commands.py`。
- Oracle 专属实现包含：`ALL_OBJECTS` / `ALL_TAB_COLS`（用 `HIDDEN_COLUMN='NO'` 排除隐藏列）/ `ALL_TAB_COMMENTS` / `ALL_CONSTRAINTS` 反射；`NUMBER` 按 precision/scale 分类、字符/字节长度、标识列和虚拟列识别；命名参数 SQL；每行/整表事务边界；规范文本 Fetch 与严格写回转换。它不调用 `vega.database` 的 MySQL 映射、SQL 或数据访问对象。
- 离线验证：配置解析与错误校验、MySQL/Oracle 分发、SQLAlchemy Oracle 引擎构造、类型映射、全文本格式、精度/字节长度/时区转换、标识符大小写和歧义检查、Unicode 源码编译均已通过。
- 真实 Oracle 疏通性验证（2026-12-20，本地 Oracle 21.0.0.0.0 XE，`XEPDB1`）：通过 `oracle_TEST` 连接反射 `TEST_EMPLOYEES`（23 列，含原生 `BLOB`/`RAW`/`INTERVAL`、CLOB、时区时间戳）；对 19 个支持列执行只读 Fetch，10 行全部返回文本；验证 `TIMESTAMP WITH TIME ZONE` 的 offset 文本读取、带 offset 值的比较条件、`TO_TIMESTAMP_TZ` 绑定往返，以及 `TIMESTAMP WITH LOCAL TIME ZONE` 的 UTC 归一化。另对 `TEST_ORDERS` 验证默认 Fetch 自动跳过 `ATTACHMENT`（BLOB）和 `CHECKSUM`（RAW），返回 18 个受支持列、10 行文本，并保留时区/CLOB/JSON 字段。期间修复了 `ALL_TAB_COLS` 字典视图选择和驱动忽略 TZ bind 的 tzinfo 的问题。**没有执行 Oracle 的 Insert/InsertAll/Delete 真实写库，没有运行 Excel UI，也没有做完整 19c 类型/权限矩阵。**
- 发行包：`pyproject.toml` 和 `scripts/python/package_release.py` 已更新并加入 `oracledb`。已用 `package-release.ps1` 的等价 Python 入口重新生成 `dist/vega-1.0.0-win-x64.zip`（2026-12-20，Python 3.14.2 / oracledb 3.4.2），打包后的隔离运行时导入自检通过，包含 MySQL 和 Oracle 后端模块及 `oracledb`。尚未在干净 Windows 虚拟机中执行安装器；第 7 节第 10 项的“不含 Oracle Client 的机器上安装运行”仍需人工验证。
