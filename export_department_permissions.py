#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""部门权限导出脚本骨架。

该脚本将通过 Odoo 的 RPC 接口查询指定部门员工的权限信息，并导出为 Excel。
当前为初始结构，数据库/接口配置需手动填写，其余逻辑将在后续步骤补充。
"""

import argparse
import logging
from dataclasses import dataclass
from xml.etree import ElementTree as ET

import xmlrpc.client

import pandas as pd
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment

# 配置日志
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    datefmt='%Y-%m-%d %H:%M:%S'
)
logger = logging.getLogger(__name__)


ODOO_COMMON_ENDPOINT = "/xmlrpc/2/common"
ODOO_OBJECT_ENDPOINT = "/xmlrpc/2/object"

"""
python export_department_permissions.py \
    --url http://127.0.0.1:8069 \
    --db your_database \
    --username your_username \
    --password your_password \
    --department-ids 4 5 6
"""


class MenuNode:
    """菜单树节点。"""

    def __init__(self, menu_id, name, display_name=None, children=None, parent=None):
        self.menu_id = menu_id
        self.name = name
        self.display_name = display_name or name
        self.children = children or []
        self.parent = parent

    def add_child(self, child):
        """添加子节点。"""
        if child not in self.children:
            self.children.append(child)
            child.parent = self

    def get_full_path(self):
        """获取完整路径（使用 display_name）。"""
        path = []
        node = self
        while node:
            path.insert(0, node.display_name)
            node = node.parent
        return " / ".join(path)


class MenuTree:
    """菜单树。"""

    def __init__(self, root=None):
        self.root = root

    def find_by_id(self, menu_id):
        """根据 ID 查找节点（递归）。"""
        if not self.root:
            return None

        def traverse(node):
            if node.menu_id == menu_id:
                return node
            for child in node.children:
                result = traverse(child)
                if result:
                    return result
            return None

        return traverse(self.root)

    def get_all_nodes(self):
        """获取所有节点（递归）。"""
        if not self.root:
            return []

        def traverse(node):
            nodes = [node]
            for child in node.children:
                nodes.extend(traverse(child))
            return nodes

        return traverse(self.root)

    def print_tree(self, prefix="", is_last=True):
        """打印树形结构（递归）。"""
        if not self.root:
            return

        def print_node(node, prefix, is_last):
            # 打印当前节点
            connector = "└── " if is_last else "├── "
            logger.debug(f"{prefix}{connector}[{node.menu_id}] {node.display_name}")

            # 更新前缀
            new_prefix = prefix + ("    " if is_last else "│   ")

            # 递归打印子节点
            children = node.children
            for i, child in enumerate(children):
                is_last_child = i == len(children) - 1
                print_node(child, new_prefix, is_last_child)

        print_node(self.root, prefix, is_last)


@dataclass
class OdooConnectionConfig:
    """Odoo RPC 连接配置。"""

    url: str  # 例如: "http://127.0.0.1:8069"
    db: str  # 数据库名称
    username: str  # 登录账号
    password: str  # 登录密码
    timeout: int = 60  # RPC 请求超时时间（秒），0 表示不限制


# 注意：所有连接配置（URL、数据库名、用户名、密码）必须通过命令行参数提供
# 不允许在代码中硬编码敏感信息
# 部门信息可以通过占位符配置，也可以通过命令行参数提供

DEPARTMENT_IDS_PLACEHOLDER = [4]  # 默认部门ID列表，可通过命令行参数覆盖
DEPARTMENT_NAMES_PLACEHOLDER = []  # 默认部门名称列表，可通过命令行参数覆盖


def parse_args():
    """解析命令行参数。

    所有连接配置和部门信息必须通过命令行参数提供。
    """

    parser = argparse.ArgumentParser(description="导出部门权限表")
    parser.add_argument(
        "--url",
        required=True,
        help="Odoo 实例 URL，例如 http://127.0.0.1:8069"
    )
    parser.add_argument(
        "--db",
        required=True,
        help="Odoo 数据库名称"
    )
    parser.add_argument(
        "--username",
        required=True,
        help="登录用户名"
    )
    parser.add_argument(
        "--password",
        required=True,
        help="登录密码"
    )
    parser.add_argument(
        "--department-ids",
        nargs="*",
        type=int,
        help="需要导出的部门 ID 列表（可选，如不提供则使用代码中的 DEPARTMENT_IDS_PLACEHOLDER）",
    )
    parser.add_argument(
        "--department-names",
        nargs="*",
        help="需要导出的部门名称列表（可选），结合 ID 过滤",
    )
    parser.add_argument(
        "--timeout",
        type=int,
        default=60,
        help="RPC 超时时长（秒），默认 60",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="仅验证连接与参数，不执行导出",
    )
    parser.add_argument(
        "--log-level",
        choices=["DEBUG", "INFO", "WARNING", "ERROR"],
        default="INFO",
        help="日志级别（默认：INFO）",
    )
    return parser.parse_args()


def get_rpc_proxy(base_url, endpoint, timeout=None):
    """创建 XML-RPC 代理。"""

    transport = None
    if timeout:
        transport = _build_timeout_transport(
            use_https=f"{base_url.rstrip('/')}{endpoint}".startswith("https"),
            timeout=timeout,
        )
    proxy = xmlrpc.client.ServerProxy(
        f"{base_url.rstrip('/')}{endpoint}", allow_none=True, transport=transport
    )
    return proxy


def _build_timeout_transport(use_https, timeout):
    """根据协议类型创建带超时配置的 Transport。"""

    if use_https:

        class TimeoutSafeTransport(xmlrpc.client.SafeTransport):
            def __init__(self, timeout_sec):
                super().__init__()
                self.timeout = timeout_sec

            def make_connection(self, host):
                connection = super().make_connection(host)
                connection.timeout = self.timeout
                return connection

        return TimeoutSafeTransport(timeout)

    class TimeoutTransport(xmlrpc.client.Transport):
        def __init__(self, timeout_sec):
            super().__init__()
            self.timeout = timeout_sec

        def make_connection(self, host):
            connection = super().make_connection(host)
            connection.timeout = self.timeout
            return connection

    return TimeoutTransport(timeout)


def authenticate(config):
    """认证并返回用户 ID。"""
    logger.info(f"正在连接 Odoo 实例: {config.url}")
    logger.info(f"数据库: {config.db}, 用户: {config.username}")
    
    common = get_rpc_proxy(config.url, ODOO_COMMON_ENDPOINT, config.timeout)
    uid = common.authenticate(config.db, config.username, config.password, {})
    if not uid:
        logger.error("Odoo 认证失败，请检查连接配置")
        raise ValueError("Odoo 认证失败，请检查连接配置。")
    
    logger.info(f"认证成功，用户 ID: {uid}")
    return uid


def search_read(model, domain, fields, config, uid, context=None):
    """封装 search_read 调用。

    参数
    ------
    model: str
        模型名称
    domain: list
        查询条件
    fields: list
        要获取的字段列表
    config: OdooConnectionConfig
        Odoo 连接配置
    uid: int
        用户 ID
    context: dict, optional
        上下文字典，默认为中文上下文 {"lang": "zh_CN"}
    """
    if context is None:
        context = {"lang": "zh_CN"}

    objects = get_rpc_proxy(config.url, ODOO_OBJECT_ENDPOINT, config.timeout)
    return objects.execute_kw(
        config.db,
        uid,
        config.password,
        model,
        "search_read",
        [domain],
        {
            "fields": fields,
            "limit": 0,
            "context": context,
        },
    )


def fetch_departments(config, uid, ids=None, names=None):
    """按照 ID 或名称获取部门。"""

    domain = []
    if ids:
        domain.append(("id", "in", ids))
    if names:
        domain.append(("name", "in", names))

    departments = search_read(
        model="hr.department",
        domain=domain,
        fields=["name", "manager_id"],
        config=config,
        uid=uid,
    )
    if not departments:
        raise ValueError("未找到匹配的部门，请检查参数。")
    return departments


def fetch_all_department_ids(config, uid, parent_ids):
    """查询指定部门及其所有子部门的 ID 列表。"""

    all_ids = set(parent_ids)
    for parent_id in parent_ids:
        # 使用 child_of 查询该部门及其所有子部门
        depts = search_read(
            model="hr.department",
            domain=[("id", "child_of", parent_id)],
            fields=["id"],
            config=config,
            uid=uid,
        )
        for dept in depts:
            all_ids.add(dept["id"])
    return list(all_ids)


def fetch_employees(config, uid, department_ids):
    """获取部门下的员工及其关联的用户。"""

    # 先查询所有子部门（包括自身）
    all_dept_ids = fetch_all_department_ids(config, uid, department_ids)

    domain = [
        ("department_id", "in", all_dept_ids),
        ("user_id", "!=", False),
    ]

    employees = search_read(
        model="hr.employee",
        domain=domain,
        fields=["name", "user_id", "department_id"],
        config=config,
        uid=uid,
    )
    return employees


def fetch_users(config, uid, user_ids):
    """获取用户基本信息和权限组。"""

    domain = [("id", "in", user_ids)]
    users = search_read(
        model="res.users",
        domain=domain,
        fields=["name", "login", "groups_id"],
        config=config,
        uid=uid,
    )
    return users


def fetch_groups(config, uid, group_ids):
    """获取权限组信息，包含名称与所属分类。"""

    groups = search_read(
        model="res.groups",
        domain=[["id", "in", list(group_ids)]],
        fields=["name", "category_id"],
        config=config,
        uid=uid,
    )
    return groups


def fetch_menus(config, uid, group_ids):
    """获取公开菜单与指定权限组关联的菜单。"""

    menu_domain = [
        "|",
        ("groups_id", "=", False),
        ("groups_id", "in", list(group_ids)),
    ]
    menus = search_read(
        model="ir.ui.menu",
        domain=menu_domain,
        fields=["name", "display_name", "parent_id", "groups_id", "action"],
        config=config,
        uid=uid,
    )
    return menus


def fetch_model_access(config, uid, group_ids):
    """获取权限组对应的 ir.model.access 记录。"""

    access = search_read(
        model="ir.model.access",
        domain=[["group_id", "in", list(group_ids)]],
        fields=[
            "name",
            "model_id",
            "group_id",
            "perm_read",
            "perm_write",
            "perm_create",
            "perm_unlink",
        ],
        config=config,
        uid=uid,
    )
    return access


def fetch_record_rules(config, uid, group_ids):
    """获取权限组关联的记录规则。"""

    rules = search_read(
        model="ir.rule",
        domain=[["groups", "in", list(group_ids)]],
        fields=["name", "domain_force", "model_id", "groups"],
        config=config,
        uid=uid,
    )
    return rules


def fetch_finance_flow_rules(config, uid):
    """获取财务流程权限规则及其关联的权限组。"""

    rules = search_read(
        model="finance.flow.rules",
        domain=[],
        fields=["name", "group_id"],
        config=config,
        uid=uid,
    )
    return rules


def fetch_views(config, uid):
    """获取所有视图。

    返回
    ------
    list: 视图列表，每个视图包含 id, name, arch_db 等字段
    """
    views = search_read(
        model="ir.ui.view",
        domain=[],
        fields=["id", "name", "arch_db", "model"],
        config=config,
        uid=uid,
    )
    return views


def extract_buttons_from_xml(arch_db, view_id):
    """从视图 XML 中提取所有按钮信息。

    参数
    ------
    arch_db: str
        视图的 XML 内容
    view_id: int
        视图 ID

    返回
    ------
    list: 按钮信息列表，每个按钮包含 name, id, groups 等属性
    """
    if not arch_db:
        return []

    buttons = []
    try:
        # 解析 XML
        root = ET.fromstring(arch_db)

        # 递归查找所有 button 元素
        def find_buttons(element, path=""):
            for child in element:
                tag = child.tag
                # 处理命名空间（如 {http://www.w3.org/2001/XMLSchema}button）
                if "}" in tag:
                    tag = tag.split("}")[-1]

                if tag == "button":
                    button_info = {
                        "view_id": view_id,
                        "name": child.get("name", ""),
                        "string": child.get("string", ""),
                        "button_id": child.get("id", ""),
                        "groups": child.get("groups", ""),
                    }
                    buttons.append(button_info)

                # 递归查找子元素
                find_buttons(child, path)

        find_buttons(root)
    except ET.ParseError as e:
        # XML 解析错误，跳过该视图
        logger.warning(f"视图 {view_id} 的 XML 解析失败: {e}")
    except Exception as e:
        # 其他错误
        logger.warning(f"处理视图 {view_id} 时出错: {e}")

    return buttons


def parse_group_ids_from_string(groups_str, group_id_map):
    """从 groups 字符串中解析权限组 ID。

    参数
    ------
    groups_str: str
        groups 属性值，可能是逗号分隔的外部 ID 或内部 ID
    group_id_map: dict
        权限组 ID 到权限组信息的映射，用于查找外部 ID 对应的内部 ID

    返回
    ------
    list: 权限组 ID 列表
    """
    if not groups_str:
        return []

    # groups 可能是逗号分隔的外部 ID，如 "base.group_user,base.group_system"
    group_ids = []
    group_external_ids = [g.strip() for g in groups_str.split(",") if g.strip()]

    # 尝试通过外部 ID 查找内部 ID
    # 注意：这里需要查询 ir.model.data 来获取外部 ID 到内部 ID 的映射
    # 但为了简化，我们先假设 groups 字符串可能是外部 ID
    # 实际使用时，可能需要通过 RPC 查询 ir.model.data 来转换

    # 如果 group_id_map 中的 group 包含完整信息，我们可以尝试匹配
    # 但更简单的方式是：在调用时传入一个外部 ID 到内部 ID 的映射
    # 这里先返回空列表，后续可以通过 RPC 查询 ir.model.data 来完善

    return group_ids


def filter_buttons_by_groups(buttons, group_ids, config, uid):
    """根据权限组过滤按钮。

    参数
    ------
    buttons: list
        按钮信息列表
    group_ids: set
        需要匹配的权限组 ID 集合
    config: OdooConnectionConfig
        Odoo 连接配置
    uid: int
        用户 ID

    返回
    ------
    list: 过滤后的按钮信息列表，每个按钮包含匹配的权限组信息
    """
    # 先获取外部 ID 到内部 ID 的映射
    # 查询 ir.model.data 获取权限组的外部 ID 映射
    group_data = search_read(
        model="ir.model.data",
        domain=[("model", "=", "res.groups")],
        fields=["res_id", "name", "module"],
        config=config,
        uid=uid,
    )

    # 构建外部 ID 到内部 ID 的映射
    external_id_to_internal = {}
    for data in group_data:
        external_id = f"{data.get('module', '')}.{data.get('name', '')}"
        res_id = data.get("res_id")
        # 处理 res_id 可能是元组格式的情况
        internal_id = _extract_id(res_id) if res_id else None
        if internal_id and external_id:
            external_id_to_internal[external_id] = internal_id

    filtered_buttons = []
    for button in buttons:
        groups_str = button.get("groups", "")
        button_name = button.get("string") or button.get("name", "")

        # 如果没有 groups 属性，说明是公开按钮
        if not groups_str:
            filtered_buttons.append({
                "view_id": button["view_id"],
                "button_name": button_name,
                "button_technical_name": button.get("name", ""),  # 按钮的技术名称
                "button_id": button.get("button_id", ""),
                "group_ids": [],  # 空列表表示公开
                "group_names": [],  # 空列表表示公开
            })
            continue

        # 解析 groups 字符串，可能是逗号分隔的外部 ID
        group_external_ids = [g.strip() for g in groups_str.split(",") if g.strip()]
        matched_group_ids = []

        for external_id in group_external_ids:
            # 尝试通过外部 ID 查找内部 ID
            internal_id = external_id_to_internal.get(external_id)
            if internal_id and internal_id in group_ids:
                matched_group_ids.append(internal_id)
            # 如果 external_id 本身就是数字字符串，尝试直接转换
            elif external_id.isdigit():
                internal_id = int(external_id)
                if internal_id in group_ids:
                    matched_group_ids.append(internal_id)

        # 如果有匹配的权限组，则保留该按钮
        if matched_group_ids:
            filtered_buttons.append({
                "view_id": button["view_id"],
                "button_name": button_name,
                "button_technical_name": button.get("name", ""),  # 按钮的技术名称
                "button_id": button.get("button_id", ""),
                "group_ids": matched_group_ids,
                "group_names": [],  # 后续会填充权限组名称
            })

    return filtered_buttons


def fetch_all_menus(config, uid):
    """获取所有菜单（包括子菜单）。"""

    menus = search_read(
        model="ir.ui.menu",
        domain=[],
        fields=["id", "name", "display_name", "parent_id", "groups_id", "action"],
        config=config,
        uid=uid,
    )
    return menus


def build_menu_tree(menus):
    """从菜单列表构建菜单树。

    参数
    ------
    menus: list
        菜单列表，每个菜单包含 id, name, display_name, parent_id 等字段

    返回
    ------
    list
        顶级菜单节点列表（每个节点包含完整的子节点树）
    """

    # 构建菜单ID到菜单信息的映射
    menu_map = {}
    for menu in menus:
        menu_id = menu.get("id")
        menu_map[menu_id] = menu

    # 构建菜单ID到节点的映射
    node_map = {}

    # 第一遍：创建所有节点
    for menu in menus:
        menu_id = menu.get("id")
        name = menu.get("name", "")
        display_name = menu.get("display_name") or name

        node = MenuNode(menu_id=menu_id, name=name, display_name=display_name)
        node_map[menu_id] = node

    # 第二遍：建立父子关系
    root_nodes = []
    for menu in menus:
        menu_id = menu.get("id")
        parent_id = menu.get("parent_id")
        node = node_map[menu_id]

        if parent_id:
            # 有父节点，添加到父节点的children中
            parent_id_value = parent_id[0] if isinstance(parent_id, (list, tuple)) else parent_id
            parent_node = node_map.get(parent_id_value)
            if parent_node:
                parent_node.add_child(node)
        else:
            # 没有父节点，是顶级菜单
            root_nodes.append(node)

    return root_nodes


def collect_leaf_menus_with_path(menu_tree_roots, all_menus):
    """收集所有叶子节点及其路径权限信息。

    参数
    ------
    menu_tree_roots: list
        顶级菜单节点列表
    all_menus: list
        所有菜单的原始数据列表

    返回
    ------
    list
        [(node, path_groups_list), ...]
        node: MenuNode 对象
        path_groups_list: 从根到当前节点的路径上每个节点的权限组集合列表
    """

    # 构建菜单ID到权限组信息的映射
    menu_groups_map = {}
    for menu in all_menus:
        menu_id = menu.get("id")
        groups = menu.get("groups_id")
        if groups:
            # 提取权限组ID
            group_ids = set()
            for group_item in groups:
                group_id = group_item[0] if isinstance(group_item, (list, tuple)) else group_item
                group_ids.add(group_id)
            menu_groups_map[menu_id] = group_ids
        else:
            # None 表示公开菜单（没有权限组限制）
            menu_groups_map[menu_id] = None

    leaf_nodes_with_path = []

    def traverse(node, path_groups_list):
        """递归遍历菜单树，收集叶子节点及其路径信息。"""
        # 获取当前节点的权限组信息
        current_groups = menu_groups_map.get(node.menu_id)

        if not node.children:
            # 叶子节点：记录节点和完整路径
            leaf_nodes_with_path.append((node, path_groups_list + [current_groups]))
        else:
            # 非叶子节点：继续遍历子节点，将当前节点的权限组信息加入路径
            new_path = path_groups_list + [current_groups]
            for child in node.children:
                traverse(child, new_path)

    # 从每个顶级菜单开始遍历
    for root in menu_tree_roots:
        traverse(root, [])

    return leaf_nodes_with_path


def filter_leaves_for_group(leaf_nodes_with_path, group_id, exclude_public=False):
    """筛选出路径上所有节点都满足权限组的叶子节点。

    参数
    ------
    leaf_nodes_with_path: list
        [(node, path_groups_list), ...] 格式的列表
    group_id: int
        权限组ID

    exclude_public: Boolean
        排除公开菜单

    返回
    ------
    list
        满足条件的 MenuNode 对象列表
    """
    result = []
    for node, path_groups in leaf_nodes_with_path:
        # 设置了排除公开菜单，这里进行过滤
        if exclude_public and all(groups is None for groups in path_groups):
            continue
        # 检查路径上所有节点是否都满足：无权限组（None）OR 包含当前权限组
        if all(groups is None or group_id in groups for groups in path_groups):
            result.append(node)
    return result


def collect_public_menus(leaf_nodes_with_path):
    """收集所有路径上都是公开菜单的叶子节点。

    参数
    ------
    leaf_nodes_with_path: list
        [(node, path_groups_list), ...] 格式的列表

    返回
    ------
    list
        公开菜单的 MenuNode 对象列表
    """
    result = []
    for node, path_groups in leaf_nodes_with_path:
        # 检查路径上所有节点是否都是公开菜单（都是 None）
        if all(groups is None for groups in path_groups):
            result.append(node)
    return result


def _extract_id(item):
    """从字段中提取ID。"""
    return item[0] if isinstance(item, (list, tuple)) else item


def _prepare_export_data(finance_flow_rules, groups, record_rules, config, uid, users):
    """准备导出所需的数据映射。

    返回
    ------
    dict: 包含所有数据映射的字典
    """
    # 收集财务规则管理的权限组ID
    finance_group_ids = set()
    for rule in finance_flow_rules:
        group_id = rule.get("group_id")
        if group_id:
            finance_group_ids.add(_extract_id(group_id))

    # 构建权限组ID到权限组信息的映射
    group_id_map = {group.get("id"): group for group in groups}

    # 查询模型技术名称
    model_id_to_model_map = {}
    if record_rules:
        model_id_set = set()
        for rule in record_rules:
            model_id = rule.get("model_id")
            if model_id:
                model_id_value = _extract_id(model_id)
                if model_id_value:
                    model_id_set.add(model_id_value)

        if model_id_set:
            models = search_read(
                model="ir.model",
                domain=[["id", "in", list(model_id_set)]],
                fields=["model"],
                config=config,
                uid=uid,
            )
            for model_info in models:
                model_id_to_model_map[model_info.get("id")] = model_info.get("model", "")

    # 构建权限组ID到记录规则信息的映射
    group_record_rules_map = {}
    if record_rules:
        for rule in record_rules:
            rule_name = rule.get("name", "")
            model_id = rule.get("model_id")
            model_name = ""
            if model_id:
                model_id_value = _extract_id(model_id)
                model_name = model_id_to_model_map.get(model_id_value, "")

            groups_field = rule.get("groups", [])
            if groups_field:
                for group_item in groups_field:
                    group_id = _extract_id(group_item)
                    if group_id not in group_record_rules_map:
                        group_record_rules_map[group_id] = []
                    group_record_rules_map[group_id].append((rule_name, model_name))

    # 构建权限组到用户的映射
    group_users_map = {}
    if users:
        for user in users:
            user_name = user.get("name", "")
            user_login = user.get("login", "")
            user_display = f"{user_name} ({user_login})" if user_name and user_login else (user_name or user_login or "")

            groups_field = user.get("groups_id", [])
            if groups_field:
                for group_item in groups_field:
                    group_id = _extract_id(group_item)
                    if group_id not in group_users_map:
                        group_users_map[group_id] = []
                    group_users_map[group_id].append(user_display)

    return {
        "finance_group_ids": finance_group_ids,
        "group_id_map": group_id_map,
        "group_record_rules_map": group_record_rules_map,
        "group_users_map": group_users_map,
    }


def _build_group_sheet_data(group_items_map, group_id_map, finance_group_ids, item_key, item_display_func=None):
    """构建权限组 sheet 数据（通用函数）。

    参数
    ------
    group_items_map: dict
        权限组到项目的映射 {group_id: [item1, item2, ...]}
    group_id_map: dict
        权限组ID到权限组信息的映射
    finance_group_ids: set
        需要排除的财务规则权限组ID集合
    item_key: str
        数据列的名称（如 "用户"、"菜单"）
    item_display_func: callable, optional
        用于转换项目的函数，如果不提供则直接使用项目本身

    返回
    ------
    tuple: (rows, merge_info)
        rows: 数据行列表
        merge_info: 合并信息列表 [(start_row, end_row, group_name), ...]
    """
    rows = []
    merge_info = []
    current_row = 0

    for group_id, items in group_items_map.items():
        if group_id in finance_group_ids:
            continue

        group = group_id_map.get(group_id)
        group_name = group.get("name", "") if group else f"权限组 {group_id}"

        # 转换和排序项目
        if item_display_func:
            display_items = [item_display_func(item) for item in items]
        else:
            display_items = list(items)

        display_items = sorted([item for item in display_items if item])

        if display_items:
            start_row = current_row
            for item in display_items:
                row_data = {"权限组": ""}
                row_data[item_key] = item
                rows.append(row_data)
                current_row += 1
            end_row = current_row - 1
            merge_info.append((start_row, end_row, group_name))
        else:
            row_data = {"权限组": group_name}
            row_data[item_key] = ""
            rows.append(row_data)
            current_row += 1

    return rows, merge_info


def _build_record_rule_sheet_data(group_record_rules_map, group_id_map, finance_group_ids):
    """构建数据权限 sheet 数据。"""
    rows = []
    merge_info = []
    current_row = 0

    for group_id, record_rule_info_list in group_record_rules_map.items():
        if group_id in finance_group_ids:
            continue

        group = group_id_map.get(group_id)
        if not group:  # 没有组表示不属于对应部门权限组，以为我们的 group_id_map 是根据指定部门来获取的，我们这里也只需要展示对应部门的权限组数据
            continue
        # group_name = group.get("name", "") if group else f"权限组 {group_id}"
        group_name = group.get("name", "")

        # 排序记录规则信息（按规则名称排序）
        record_rule_info_list = sorted(record_rule_info_list, key=lambda x: x[0] if x[0] else "")

        if record_rule_info_list:
            start_row = current_row
            for rule_name, model_name in record_rule_info_list:
                rows.append({
                    "权限组": "",
                    "数据权限": rule_name,
                    "模型": model_name,
                })
                current_row += 1
            end_row = current_row - 1
            merge_info.append((start_row, end_row, group_name))
        else:
            rows.append({
                "权限组": group_name,
                "数据权限": "",
                "模型": "",
            })
            current_row += 1

    return rows, merge_info


def _build_user_groups_sheet_data(users, group_id_map, finance_group_ids):
    """构建用户权限组 sheet 数据（以用户为维度）。

    参数
    ------
    users: list
        用户列表
    group_id_map: dict
        权限组ID到权限组信息的映射
    finance_group_ids: set
        财务规则权限组ID集合

    返回
    ------
    tuple: (rows, merge_info)
        rows: 数据行列表
        merge_info: 合并信息列表 [(start_row, end_row, user_name, finance_groups_str), ...]
    """
    # 构建用户到权限组的映射（普通权限组）
    user_groups_map = {}
    # 构建用户到财务规则权限组的映射
    user_finance_groups_map = {}
    
    for user in users:
        user_name = user.get("name", "")
        user_login = user.get("login", "")
        user_display = f"{user_name} ({user_login})" if user_name and user_login else (user_name or user_login or "")

        if not user_display:
            continue

        groups_field = user.get("groups_id", [])
        if not groups_field:
            continue

        group_names = []
        finance_group_names = []

        for group_item in groups_field:
            group_id = _extract_id(group_item)
            group = group_id_map.get(group_id)
            if not group:
                continue

            group_name = group.get("name", "")
            if not group_name:
                continue

            if group_id in finance_group_ids:
                # 财务规则权限组
                finance_group_names.append(group_name)
            else:
                # 普通权限组
                group_names.append(group_name)

        if group_names:
            # 排序权限组名称
            group_names = sorted(group_names)
            user_groups_map[user_display] = group_names

        if finance_group_names:
            # 排序财务规则权限组名称
            finance_group_names = sorted(finance_group_names)
            user_finance_groups_map[user_display] = finance_group_names

    # 构建行数据和合并信息
    rows = []
    merge_info = []
    current_row = 0

    # 获取所有用户（包括只有财务规则权限组的用户）
    all_users = set(user_groups_map.keys()) | set(user_finance_groups_map.keys())

    # 按用户名排序
    for user_display in sorted(all_users):
        group_names = user_groups_map.get(user_display, [])
        finance_group_names = user_finance_groups_map.get(user_display, [])
        finance_groups_str = "\r\n".join(finance_group_names) if finance_group_names else ""

        if group_names:
            start_row = current_row
            # 每个权限组一行
            for group_name in group_names:
                rows.append({
                    "用户": "",  # 先留空，后续合并单元格时填充
                    "权限组": group_name,
                    "财务规则权限组": "",  # 先留空，后续合并单元格时填充
                })
                current_row += 1
            end_row = current_row - 1

            # 记录合并信息（包括用户列和财务规则权限组列）
            merge_info.append((start_row, end_row, user_display, finance_groups_str))
        elif finance_group_names:
            # 只有财务规则权限组，没有普通权限组的情况
            rows.append({
                "用户": user_display,
                "权限组": "",
                "财务规则权限组": finance_groups_str,
            })
            current_row += 1

    return rows, merge_info


def _build_view_button_sheet_data(filtered_buttons, group_id_map):
    """构建视图按钮权限 sheet 数据。

    参数
    ------
    filtered_buttons: list
        过滤后的按钮信息列表，每个按钮包含 view_id, button_name, group_ids 等
    group_id_map: dict
        权限组ID到权限组信息的映射

    返回
    ------
    tuple: (rows, merge_info)
        rows: 数据行列表
        merge_info: 合并信息列表 [(start_row, end_row, view_id, button_name), ...]
    """
    rows = []
    merge_info = []
    current_row = 0

    # 为每个按钮填充权限组名称
    for button in filtered_buttons:
        view_id = button["view_id"]
        button_name = button["button_name"]
        button_technical_name = button.get("button_technical_name", "")
        button_id = button.get("button_id", "")
        view_external_id = button.get("view_external_id", "")
        group_ids = button.get("group_ids", [])

        # 构建 external_id：视图的 external_id + 按钮的技术名称
        if view_external_id and button_technical_name:
            external_id = f"{view_external_id}.{button_technical_name}"
        elif view_external_id:
            external_id = view_external_id
        elif button_technical_name:
            external_id = button_technical_name
        else:
            external_id = ""

        # 获取权限组名称
        group_names = []
        if group_ids:
            for gid in group_ids:
                group = group_id_map.get(gid)
                if group:
                    group_name = group.get("name", "")
                    if group_name:
                        group_names.append(group_name)
            group_names = sorted(group_names)
        else:
            # 空列表表示公开按钮
            group_names = ["公开"]

        # 构建按钮显示名称（包含 button_id 如果有）
        if button_id:
            display_name = f"{button_name} ({button_id})"
        else:
            display_name = button_name

        if group_names:
            start_row = current_row
            # 每个权限组一行
            for group_name in group_names:
                rows.append({
                    "视图 id": "",  # 先留空，后续合并单元格时填充
                    "按钮名称": "",  # 先留空，后续合并单元格时填充
                    "external_id": "",  # 先留空，后续合并单元格时填充
                    "权限": group_name,
                })
                current_row += 1
            end_row = current_row - 1

            # 记录合并信息（包含 external_id）
            merge_info.append((start_row, end_row, view_id, display_name, external_id))
        else:
            # 没有权限组的情况（理论上不应该出现）
            rows.append({
                "视图 id": view_id,
                "按钮名称": display_name,
                "external_id": external_id,
                "权限": "",
            })
            current_row += 1

    return rows, merge_info


def _merge_view_button_cells(worksheet, merge_info):
    """合并视图按钮权限 sheet 的视图 id、按钮名称和 external_id 列。

    参数
    ------
    worksheet: openpyxl worksheet
        Excel 工作表对象
    merge_info: list
        合并信息列表 [(start_row, end_row, view_id, button_name, external_id), ...]
    """
    for merge_item in merge_info:
        if len(merge_item) == 5:
            start_row, end_row, view_id, button_name, external_id = merge_item
        else:
            # 兼容旧格式
            start_row, end_row, view_id, button_name = merge_item
            external_id = ""
        
        excel_start_row = start_row + 2  # 表头+1，openpyxl从1开始+1
        excel_end_row = end_row + 2

        # 合并视图 id 列（第1列，A列）
        if excel_start_row != excel_end_row:
            worksheet.merge_cells(f"A{excel_start_row}:A{excel_end_row}")
        worksheet.cell(row=excel_start_row, column=1, value=view_id)

        # 合并按钮名称列（第2列，B列）
        if excel_start_row != excel_end_row:
            worksheet.merge_cells(f"B{excel_start_row}:B{excel_end_row}")
        worksheet.cell(row=excel_start_row, column=2, value=button_name)

        # 合并 external_id 列（第3列，C列）
        if excel_start_row != excel_end_row:
            worksheet.merge_cells(f"C{excel_start_row}:C{excel_end_row}")
        worksheet.cell(row=excel_start_row, column=3, value=external_id)


def _merge_group_cells(worksheet, merge_info, column=1):
    """合并权限组列的单元格。

    参数
    ------
    worksheet: openpyxl worksheet
        Excel 工作表对象
    merge_info: list
        合并信息列表 [(start_row, end_row, group_name), ...]
    column: int
        要合并的列号（默认1，即A列）
    """
    column_letter = get_column_letter(column)
    for start_row, end_row, group_name in merge_info:
        excel_start_row = start_row + 2  # 表头+1，openpyxl从1开始+1
        excel_end_row = end_row + 2

        if excel_start_row != excel_end_row:
            worksheet.merge_cells(f"{column_letter}{excel_start_row}:{column_letter}{excel_end_row}")
        worksheet.cell(row=excel_start_row, column=column, value=group_name)


def _merge_user_groups_cells(worksheet, merge_info):
    """合并用户权限组 sheet 的用户列和财务规则权限组列。

    参数
    ------
    worksheet: openpyxl worksheet
        Excel 工作表对象
    merge_info: list
        合并信息列表 [(start_row, end_row, user_name, finance_groups_str), ...]
    """
    for merge_item in merge_info:
        if len(merge_item) == 4:
            start_row, end_row, user_name, finance_groups_str = merge_item
        else:
            # 兼容旧格式
            start_row, end_row, user_name = merge_item
            finance_groups_str = ""
        
        excel_start_row = start_row + 2  # 表头+1，openpyxl从1开始+1
        excel_end_row = end_row + 2

        # 合并用户列（第1列，A列）
        if excel_start_row != excel_end_row:
            worksheet.merge_cells(f"A{excel_start_row}:A{excel_end_row}")
        worksheet.cell(row=excel_start_row, column=1, value=user_name)

        # 合并财务规则权限组列（第3列，C列）
        if excel_start_row != excel_end_row:
            worksheet.merge_cells(f"C{excel_start_row}:C{excel_end_row}")
        cell = worksheet.cell(row=excel_start_row, column=3, value=finance_groups_str)
        # 设置单元格格式为自动换行，以便正确显示换行符
        cell.alignment = Alignment(wrap_text=True, vertical='top')


def collect_view_buttons(config, uid, group_ids):
    """收集视图按钮权限数据。

    参数
    ------
    config: OdooConnectionConfig
        Odoo 连接配置
    uid: int
        用户 ID
    group_ids: set
        需要匹配的权限组 ID 集合

    返回
    ------
    list: 过滤后的按钮信息列表
    """
    # 获取所有视图
    views = fetch_views(config, uid)
    logger.info(f"获取到 {len(views)} 个视图")

    # 获取视图的 external_id 映射
    view_ids = [view.get("id") for view in views if view.get("id")]
    view_external_id_map = {}
    if view_ids:
        view_data = search_read(
            model="ir.model.data",
            domain=[("model", "=", "ir.ui.view"), ("res_id", "in", view_ids)],
            fields=["res_id", "name", "module"],
            config=config,
            uid=uid,
        )
        for data in view_data:
            res_id = data.get("res_id")
            internal_id = _extract_id(res_id) if res_id else None
            if internal_id:
                module = data.get("module", "")
                name = data.get("name", "")
                if module and name:
                    external_id = f"{module}.{name}"
                    view_external_id_map[internal_id] = external_id

    # 提取所有按钮
    all_buttons = []
    for view in views:
        view_id = view.get("id")
        arch_db = view.get("arch_db", "")
        buttons = extract_buttons_from_xml(arch_db, view_id)
        all_buttons.extend(buttons)

    logger.info(f"提取到 {len(all_buttons)} 个按钮")

    # 根据权限组过滤按钮
    filtered_buttons = filter_buttons_by_groups(all_buttons, group_ids, config, uid)
    logger.info(f"过滤后剩余 {len(filtered_buttons)} 个按钮")

    # 为每个按钮添加视图的 external_id
    for button in filtered_buttons:
        view_id = button["view_id"]
        button["view_external_id"] = view_external_id_map.get(view_id, "")

    return filtered_buttons


def export_to_excel(group_menus_map, public_menus, groups, config, uid, users=None,
                    finance_flow_rules=None, record_rules=None, view_buttons=None, output_path="部门权限导出.xlsx"):
    """导出权限组菜单和公开菜单到 Excel。

    参数
    ------
    group_menus_map: dict
        权限组菜单映射 {group_id: [MenuNode, ...]}
    public_menus: list
        公开菜单列表 [MenuNode, ...]
    groups: list
        权限组信息列表，用于获取权限组名称
    config: OdooConnectionConfig
        Odoo 连接配置
    uid: int
        用户 ID
    finance_flow_rules: list, optional
        财务流程规则列表，用于排除和单独展示
    record_rules: list, optional
        记录规则列表，用于展示数据权限
    view_buttons: list, optional
        视图按钮信息列表，用于展示视图按钮权限
    output_path: str
        输出文件路径
    """
    # 准备导出数据
    data = _prepare_export_data(finance_flow_rules, groups, record_rules, config, uid, users)
    finance_group_ids = data["finance_group_ids"]
    group_id_map = data["group_id_map"]
    group_record_rules_map = data["group_record_rules_map"]
    group_users_map = data["group_users_map"]

    # 构建各个 sheet 的数据
    user_rows, user_merge_info = _build_group_sheet_data(
        group_users_map, group_id_map, finance_group_ids, "用户"
    )

    user_groups_rows, user_groups_merge_info = _build_user_groups_sheet_data(
        users, group_id_map, finance_group_ids
    )

    menu_rows, menu_merge_info = _build_group_sheet_data(
        group_menus_map, group_id_map, finance_group_ids, "菜单",
        item_display_func=lambda node: node.display_name
    )

    record_rule_rows, record_rule_merge_info = _build_record_rule_sheet_data(
        group_record_rules_map, group_id_map, finance_group_ids
    )

    # 构建公开菜单数据
    public_menu_rows = []
    for node in public_menus:
        if node.display_name:
            public_menu_rows.append({"公开菜单": node.display_name})

    # 构建财务规则数据
    finance_rule_rows = []
    if finance_flow_rules:
        for rule in finance_flow_rules:
            rule_name = rule.get("name", "")
            if rule_name:
                finance_rule_rows.append({"规则名称": rule_name})

    # 构建视图按钮权限 sheet 数据
    view_button_rows = []
    view_button_merge_info = []
    if view_buttons:
        view_button_rows, view_button_merge_info = _build_view_button_sheet_data(
            view_buttons, group_id_map
        )

    # 导出到 Excel
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        # Sheet 1: 用户权限组
        if user_groups_rows:
            df_user_groups = pd.DataFrame(user_groups_rows)
            df_user_groups.to_excel(writer, sheet_name="用户权限组", index=False)
            _merge_user_groups_cells(writer.sheets["用户权限组"], user_groups_merge_info)

        # Sheet 2: 权限组用户
        if user_rows:
            df_users = pd.DataFrame(user_rows)
            df_users.to_excel(writer, sheet_name="权限组用户", index=False)
            _merge_group_cells(writer.sheets["权限组用户"], user_merge_info)

        # Sheet 3: 权限组菜单
        df_menus = pd.DataFrame(menu_rows)
        df_menus.to_excel(writer, sheet_name="权限组菜单", index=False)
        _merge_group_cells(writer.sheets["权限组菜单"], menu_merge_info)

        # Sheet 4: 数据权限
        if record_rule_rows:
            df_record_rules = pd.DataFrame(record_rule_rows)
            df_record_rules.to_excel(writer, sheet_name="数据权限", index=False)
            _merge_group_cells(writer.sheets["数据权限"], record_rule_merge_info)

        # Sheet 5: 公开菜单
        if public_menu_rows:
            df_public = pd.DataFrame(public_menu_rows)
            df_public.to_excel(writer, sheet_name="公开菜单", index=False)

        # Sheet 6: 财务规则权限组
        if finance_rule_rows:
            df_finance = pd.DataFrame(finance_rule_rows)
            df_finance.to_excel(writer, sheet_name="财务规则权限组", index=False)

        # Sheet 7: 视图按钮权限
        if view_button_rows:
            df_view_buttons = pd.DataFrame(view_button_rows)
            df_view_buttons.to_excel(writer, sheet_name="视图按钮权限", index=False)
            _merge_view_button_cells(writer.sheets["视图按钮权限"], view_button_merge_info)

    logger.info(f"导出完成，文件路径：{output_path}")


def _build_access_index(access_list):
    """将 ir.model.access 的记录构建成 {group_id: {perm1, perm2, ...}} 结构。

    参数
    ------
    access_list: list
        调用 search_read 获取的访问权限列表。每条记录包含 group_id、模型以及读写增删等权限布尔值。

    返回
    ------
    dict
        以权限组 ID 为键，值为该组拥有的权限集合，如 {'perm_read', 'perm_write'}。
        若某组没有任何权限（例如全部为 False），则不会包含在结果中。
    """

    index = {}
    for item in access_list:
        group_id = item.get("group_id")
        if not group_id:
            continue
        gid = group_id[0]
        perms = set()
        for perm in ("perm_read", "perm_write", "perm_create", "perm_unlink"):
            if item.get(perm):
                perms.add(perm)
        if not perms:
            continue
        index.setdefault(gid, set()).update(perms)
    return index


def print_menu_tree(menu_tree_roots, limit=10):
    """打印菜单树结构用于校验。

    参数
    ------
    menu_tree_roots: list
        顶级菜单节点列表
    limit: int
        最多打印的顶级菜单数量，默认10个
    """
    logger.debug("=" * 80)
    logger.debug(f"菜单树结构（前{min(limit, len(menu_tree_roots))}个顶级菜单）：")
    logger.debug("=" * 80)
    for i, root in enumerate(menu_tree_roots[:limit]):
        logger.debug(f"\n【顶级菜单 {i+1}】")
        MenuTree(root=root).print_tree()
    if len(menu_tree_roots) > limit:
        logger.debug(f"\n... 还有 {len(menu_tree_roots) - limit} 个顶级菜单未显示")
    logger.debug("=" * 80)


def main():
    """执行权限导出流程。

    后续步骤将依次补充：
    1. 参数解析与校验。
    2. 建立到 Odoo 的 RPC 连接。
    3. 获取部门、用户、权限组、菜单、访问权限、记录规则等数据。
    4. 使用 pandas 构建 Excel 数据。
    5. 输出 Excel 文件。
    """

    args = parse_args()
    
    # 设置日志级别
    log_level = getattr(logging, args.log_level.upper())
    logger.setLevel(log_level)
    logging.getLogger().setLevel(log_level)
    
    logger.info("=" * 80)
    logger.info("开始执行部门权限导出任务")
    logger.info("=" * 80)
    
    # 连接配置必须通过命令行提供，不允许使用占位符
    config = OdooConnectionConfig(
        url=args.url,
        db=args.db,
        username=args.username,
        password=args.password,
        timeout=args.timeout,
    )

    uid = authenticate(config)

    # 部门信息可以使用占位符或命令行参数
    department_ids = args.department_ids if args.department_ids else DEPARTMENT_IDS_PLACEHOLDER
    department_names = args.department_names if args.department_names else DEPARTMENT_NAMES_PLACEHOLDER
    
    logger.info(f"开始查询部门信息，部门ID: {department_ids}")
    departments = fetch_departments(
        config=config,
        uid=uid,
        ids=department_ids,
        names=department_names if department_names else None,
    )
    department_ids = [dep["id"] for dep in departments]
    logger.info(f"查询到 {len(departments)} 个部门")

    logger.info("开始查询部门员工信息")
    employees = fetch_employees(config=config, uid=uid, department_ids=department_ids)
    user_ids = list({emp["user_id"][0] for emp in employees if emp.get("user_id")})
    logger.info(f"查询到 {len(employees)} 个员工，{len(user_ids)} 个用户")

    logger.info("开始查询用户和权限组信息")
    users = fetch_users(config=config, uid=uid, user_ids=user_ids)
    # 获取对应部门的所有用户的权限组
    all_group_ids = set()
    for user in users:
        for group in user.get("groups_id", []):
            all_group_ids.add(group)

    groups = fetch_groups(config=config, uid=uid, group_ids=all_group_ids) if all_group_ids else []
    logger.info(f"查询到 {len(groups)} 个权限组")
    
    # 获取所有菜单并构建菜单树
    logger.info("开始查询菜单信息并构建菜单树")
    all_menus = fetch_all_menus(config=config, uid=uid)
    menu_tree_roots = build_menu_tree(all_menus)
    logger.info(f"构建菜单树完成，顶级菜单数量: {len(menu_tree_roots)}")

    # 打印菜单树结构用于校验（调试模式）
    # print_menu_tree(menu_tree_roots, limit=10)

    logger.info("开始查询记录规则")
    record_rules = (
        fetch_record_rules(config=config, uid=uid, group_ids=all_group_ids)
        if all_group_ids
        else []
    )
    logger.info(f"查询到 {len(record_rules)} 条记录规则")

    # 获取财务流程权限规则
    logger.info("开始查询财务流程权限规则")
    finance_flow_rules = fetch_finance_flow_rules(config=config, uid=uid)
    logger.info(f"查询到 {len(finance_flow_rules)} 条财务流程规则")

    # 一次性收集所有叶子节点及其路径信息
    logger.info("开始处理菜单树，收集叶子节点")
    leaf_nodes_with_path = collect_leaf_menus_with_path(menu_tree_roots, all_menus)

    # 收集公开菜单（路径上所有节点都是公开菜单的叶子节点）
    public_menus = collect_public_menus(leaf_nodes_with_path)

    # 对每个权限组，筛选满足条件的叶子节点
    logger.info("开始为每个权限组筛选菜单")
    group_menus_map = {}
    for group_id in all_group_ids:
        group_menus_map[group_id] = filter_leaves_for_group(leaf_nodes_with_path, group_id, True)

    # 输出统计信息
    logger.info(f"公开菜单数量: {len(public_menus)}")
    logger.info(f"权限组数量: {len(group_menus_map)}")
    for group_id, menus in list(group_menus_map.items()):
        logger.debug(f"权限组 {group_id} 的菜单数量: {len(menus)}")

    # 收集视图按钮权限数据
    logger.info("开始收集视图按钮权限数据")
    # 将 all_group_ids 转换为整数集合（处理可能的元组格式）
    group_ids_set = set()
    for gid in all_group_ids:
        if isinstance(gid, (list, tuple)):
            group_ids_set.add(gid[0])
        else:
            group_ids_set.add(gid)
    
    view_buttons = collect_view_buttons(config, uid, group_ids_set)

    # 导出到 Excel
    logger.info("开始导出数据到 Excel")
    export_to_excel(group_menus_map, public_menus, groups, config, uid,
                    users=users, finance_flow_rules=finance_flow_rules, record_rules=record_rules,
                    view_buttons=view_buttons)
    logger.info("=" * 80)
    logger.info("权限导出任务完成")
    logger.info("=" * 80)


if __name__ == "__main__":
    main()
