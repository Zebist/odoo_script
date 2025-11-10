# Odoo 部门权限导出工具 / Odoo Department Permission Export Tool

[中文](#中文) | [English](#english)

---

## 中文

### 概述

本脚本通过 Odoo 的 RPC（XML-RPC）接口导出部门权限信息，并生成详细的 Excel 报告。它可以分析指定部门的用户权限、菜单访问、记录规则和视图按钮权限。

**版本支持**：本脚本支持 Odoo v14 版本。

### 功能特性

- **用户权限组**：导出指定部门所有用户的权限组
- **菜单访问**：列出每个权限组可访问的菜单（仅最子级菜单）
- **记录规则**：显示每个权限组的数据访问规则（ir.rule）
- **公开菜单**：列出所有公开菜单（没有权限组的菜单）
- **财务规则权限组**：单独展示财务流程规则及其关联的权限组
- **视图按钮权限**：从视图 XML 文件中提取并分析按钮权限

### 环境要求

- Python 3.6+
- 所需依赖包：
  ```bash
  pip install pandas openpyxl
  ```

### 配置说明

**重要**：所有连接配置（URL、数据库名、用户名、密码）必须通过命令行参数提供，不允许在代码中硬编码敏感信息。

部门信息可以在代码中配置默认值（可选）：

在 `export_department_permissions.py` 文件中可以编辑部门占位符：

```python
DEPARTMENT_IDS_PLACEHOLDER = [4]  # 默认部门ID列表，可通过命令行参数覆盖
DEPARTMENT_NAMES_PLACEHOLDER = []  # 默认部门名称列表（可选）
```

### 使用方法

#### 方法一：使用代码中的部门占位符

如果已在代码中配置了 `DEPARTMENT_IDS_PLACEHOLDER`，可以只提供连接配置：

```bash
python export_department_permissions.py \
    --url http://127.0.0.1:8069 \
    --db 数据库名称 \
    --username 用户名 \
    --password 密码
```

脚本将使用代码中配置的 `DEPARTMENT_IDS_PLACEHOLDER` 作为部门ID列表。

#### 方法二：通过命令行指定所有参数

```bash
python export_department_permissions.py \
    --url http://127.0.0.1:8069 \
    --db 数据库名称 \
    --username 用户名 \
    --password 密码 \
    --department-ids 4 5 6
```

如果提供了 `--department-ids` 参数，将覆盖代码中的占位符配置。

#### 命令行选项

**必填参数**：
- `--url`: Odoo 实例 URL（例如：http://127.0.0.1:8069）
- `--db`: 数据库名称
- `--username`: 登录用户名
- `--password`: 登录密码

**可选参数**：
- `--department-ids`: 要导出的部门ID列表（空格分隔）。如不提供，则使用代码中的 `DEPARTMENT_IDS_PLACEHOLDER`
- `--department-names`: 要导出的部门名称列表（空格分隔，可选）
- `--timeout`: RPC 请求超时时间（秒，默认：60）
- `--log-level`: 日志级别（DEBUG、INFO、WARNING、ERROR，默认：INFO）
- `--dry-run`: 仅验证连接与参数，不执行导出

#### 日志级别使用示例

**使用默认日志级别（INFO）**：

```bash
python export_department_permissions.py \
    --url http://127.0.0.1:8069 \
    --db 数据库名称 \
    --username 用户名 \
    --password 密码 \
    --department-ids 4
```

**使用 DEBUG 级别查看详细信息**：

```bash
python export_department_permissions.py \
    --url http://127.0.0.1:8069 \
    --db 数据库名称 \
    --username 用户名 \
    --password 密码 \
    --department-ids 4 \
    --log-level DEBUG
```

### 输出 Excel 结构

脚本生成的 Excel 文件包含以下工作表：

1. **用户权限组**
   - 列：用户、权限组、财务规则权限组
   - 每个权限组一行，用户单元格合并
   - 财务规则权限组使用换行分隔

2. **权限组用户**
   - 列：权限组、用户
   - 每个用户一行，权限组单元格合并

3. **权限组菜单**
   - 列：权限组、菜单
   - 每个菜单一行，权限组单元格合并
   - 仅显示最子级菜单（最深层的子菜单）

4. **数据权限**
   - 列：权限组、数据权限、模型
   - 每个记录规则一行，权限组单元格合并
   - 显示记录规则名称和技术模型名称

5. **公开菜单**
   - 列：公开菜单
   - 列出所有公开菜单（没有权限组的菜单）

6. **财务规则权限组**
   - 列：规则名称
   - 列出财务流程规则

7. **视图按钮权限**
   - 列：视图 id、按钮名称、external_id、权限
   - 每个权限组一行，视图 id 和按钮名称单元格合并
   - external_id 格式：`视图的external_id.按钮的技术名称`

### 注意事项

- 脚本使用中文上下文（`lang: zh_CN`）进行所有 RPC 查询，确保输出为中文
- 财务规则权限组从主要权限组工作表中排除
- 仅导出最子级菜单（没有子菜单的菜单）
- 视图按钮权限包括公开按钮和匹配指定权限组的按钮
- 支持部门层级查询（自动包含子部门）

### 故障排除

- **连接超时**：增加配置中的 `timeout` 值
- **XML 解析错误**：某些视图可能包含无效的 XML，脚本会跳过并显示警告
- **缺少外部 ID**：并非所有视图都有外部 ID，脚本会优雅处理

### 技术说明

- 使用 Odoo 14 语法
- 通过 XML-RPC 接口连接 Odoo
- 使用 pandas 和 openpyxl 处理 Excel 导出
- 支持单元格合并和格式化
- 自动处理权限组 ID 的多种格式（元组/整数）

### 开发说明

脚本采用模块化设计，主要函数包括：

- `fetch_*`: 数据获取函数
- `_build_*_sheet_data`: 构建 Excel 工作表数据
- `_merge_*_cells`: 合并单元格函数
- `collect_view_buttons`: 收集视图按钮权限数据
- `export_to_excel`: 主导出函数

所有函数都有详细的文档字符串，便于维护和扩展。

---

## English

### Overview

This script exports department permission information from Odoo via RPC (XML-RPC) and generates a comprehensive Excel report. It analyzes user permissions, menu access, record rules, and view button permissions for specified departments.

**Version Support**: This script supports Odoo v14.

### Features

- **User Permission Groups**: Export all permission groups for users in specified departments
- **Menu Access**: List accessible menus for each permission group (only leaf-level menus)
- **Record Rules**: Display data access rules (ir.rule) for each permission group
- **Public Menus**: List all public menus (menus without permission groups)
- **Finance Flow Rules**: Separate sheet for finance flow rules and their associated permission groups
- **View Button Permissions**: Extract and analyze button permissions from view XML files

### Requirements

- Python 3.6+
- Required packages:
  ```bash
  pip install pandas openpyxl
  ```

### Configuration

**Important**: All connection settings (URL, database name, username, password) must be provided via command line arguments. Sensitive information must not be hardcoded in the script.

Department information can be configured as default values in the code (optional):

You can edit department placeholders in `export_department_permissions.py`:

```python
DEPARTMENT_IDS_PLACEHOLDER = [4]  # Default department ID list, can be overridden by command line arguments
DEPARTMENT_NAMES_PLACEHOLDER = []  # Default department names list (optional)
```

### Usage

#### Method 1: Using Department Placeholder in Code

If you have configured `DEPARTMENT_IDS_PLACEHOLDER` in the code, you only need to provide connection settings:

```bash
python export_department_permissions.py \
    --url http://127.0.0.1:8069 \
    --db your_database \
    --username your_username \
    --password your_password
```

The script will use the `DEPARTMENT_IDS_PLACEHOLDER` configured in the code as the department ID list.

#### Method 2: Specify All Parameters via Command Line

```bash
python export_department_permissions.py \
    --url http://127.0.0.1:8069 \
    --db your_database \
    --username your_username \
    --password your_password \
    --department-ids 4 5 6
```

If `--department-ids` is provided, it will override the placeholder configuration in the code.

#### Command Line Options

**Required Arguments**:
- `--url`: Odoo instance URL (e.g., http://127.0.0.1:8069)
- `--db`: Database name
- `--username`: Login username
- `--password`: Login password

**Optional Arguments**:
- `--department-ids`: List of department IDs to export (space-separated). If not provided, uses `DEPARTMENT_IDS_PLACEHOLDER` from code
- `--department-names`: List of department names to export (space-separated, optional)
- `--timeout`: RPC request timeout in seconds (default: 60)
- `--log-level`: Log level (DEBUG, INFO, WARNING, ERROR, default: INFO)
- `--dry-run`: Only validate connection and parameters, do not execute export

#### Log Level Usage Examples

**Using default log level (INFO)**:

```bash
python export_department_permissions.py \
    --url http://127.0.0.1:8069 \
    --db your_database \
    --username your_username \
    --password your_password \
    --department-ids 4
```

**Using DEBUG level to view detailed information**:

```bash
python export_department_permissions.py \
    --url http://127.0.0.1:8069 \
    --db your_database \
    --username your_username \
    --password your_password \
    --department-ids 4 \
    --log-level DEBUG
```

### Output Excel Structure

The script generates an Excel file with the following sheets:

1. **用户权限组 (User Permission Groups)**
   - Columns: User, Permission Group, Finance Rule Permission Groups
   - Each permission group per row, user cells merged

2. **权限组用户 (Permission Group Users)**
   - Columns: Permission Group, User
   - Each user per row, permission group cells merged

3. **权限组菜单 (Permission Group Menus)**
   - Columns: Permission Group, Menu
   - Each menu per row, permission group cells merged
   - Only displays leaf-level menus (deepest child menus)

4. **数据权限 (Data Permissions)**
   - Columns: Permission Group, Data Permission, Model
   - Each record rule per row, permission group cells merged
   - Shows record rule names and technical model names

5. **公开菜单 (Public Menus)**
   - Columns: Public Menu
   - Lists all public menus (menus without permission groups)

6. **财务规则权限组 (Finance Rule Permission Groups)**
   - Columns: Rule Name
   - Lists finance flow rules

7. **视图按钮权限 (View Button Permissions)**
   - Columns: View ID, Button Name, External ID, Permission
   - Each permission group per row, view ID and button name cells merged
   - External ID format: `view_external_id.button_technical_name`

### Notes

- The script uses Chinese context (`lang: zh_CN`) for all RPC queries to ensure Chinese output
- Finance rule permission groups are excluded from the main permission group sheets
- Only leaf-level menus are exported (menus without children)
- View button permissions include both public buttons and buttons matching specified permission groups

### Troubleshooting

- **Connection Timeout**: Increase the `timeout` value in configuration
- **XML Parse Errors**: Some views may have invalid XML, the script will skip them with warnings
- **Missing External IDs**: Not all views have external IDs, the script handles this gracefully
