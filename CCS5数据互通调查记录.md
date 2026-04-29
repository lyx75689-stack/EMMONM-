# CCS5 数据互通调查记录

## 当前已确认

- 当前三和眼镜管理系统已备份，并已升级为本地 SQLite 存储。
- 当前系统数据库位置：`data/glasses-factory.sqlite`
- Parallels 虚拟机位置：`/Users/emmonm/Parallels/Windows 11.pvm`
- 虚拟机名称：`Windows 11`
- 虚拟机状态：`suspended`
- Parallels 已启用 Mac 用户目录共享和 Documents/Desktop 共享，这意味着 Windows 内大概率可以访问 Mac 的桌面/文档目录，便于导出 Excel/CSV 后导入当前系统。

## 初步判断

CCS5 数据互通有三条路线：

1. 表格导入：从 CCS5 导出订单、库存、物料、客户等 Excel/CSV，再导入当前系统。风险最低，适合先做字段映射。
2. 数据库直连：确认 CCS5 后端数据库类型后读取，例如 SQL Server、Access、SQLite、Firebird、MySQL 等。适合做定时同步。
3. 接口/ODBC：如果 CCS5 提供 API、ODBC 或报表数据源，可做较稳定的半自动/自动同步。

## 下一步需要在 Windows/CCS5 内确认

- CCS5 安装目录。
- CCS5 是否有“导出 Excel/CSV”功能。
- CCS5 是否有数据库连接配置文件，例如 `.ini`、`.dsn`、`.udl`、`.config`。
- 是否安装了 SQL Server 或其他数据库服务。
- 订单、物料、库存、模具等字段名称和样例。

## 安全边界

下一步如果要登录 CCS5、读取数据库或导出业务数据，需要用户明确确认读取哪些数据，以及是否允许把这些数据同步到当前系统的 SQLite 数据库。
