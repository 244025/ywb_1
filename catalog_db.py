# -*- coding: utf-8 -*-
"""产品名、产品详情、config、PID 存在 MySQL。

连接读取顺序：环境变量 > 本目录 mysql.json > 上一级目录 mysql.json。
和爬虫共用同一个库时，这四张表用 catalog_ 前缀，不碰 sogou_ads 广告表。

索引按实际查询来：

- 产品：状态 + 上线次数 + 原表顺序；1v1 状态；名字和匹配 key
- 详情：原名、清洗名，以及各自的匹配 key。介绍不建索引
- config：产品 key + 主键顺序，产品 key + 计划名。每一轮计划单独一行
- PID： (status, sort_order)。领取「未用」的第一条时按这个索引定位，并 FOR UPDATE

名字列用 utf8mb4_bin，避免大小写被当成同一个产品。
领取 PID 和写入 config 在同一个事务里完成。
表和字段都写了中文 COMMENT。表已经存在时，下次连接会用 ALTER 把注释补上。
"""

from __future__ import annotations

import json
import os
import re
from pathlib import Path

ROOT = Path(__file__).resolve().parent

_KEY_RE = re.compile(r"[\s\-_/]+")
_DB_NAME_RE = re.compile(r"^[A-Za-z0-9_]+$")
_STATUS_FIELDS = {"status", "one_v_one_status", "upload_count"}
_schema_ready = False


def product_key(name: str) -> str:
    """与 data_loader.product_key 保持一致。"""
    return _KEY_RE.sub("", (name or "")).lower()


def plan_cpc_seq(plan: str) -> int:
    match = re.search(r"-cpc-(\d+)\s*$", (plan or "").strip(), flags=re.I)
    return int(match.group(1)) if match else 0


def load_mysql_config() -> dict:
    data: dict = {}
    for path in (ROOT / "mysql.json", ROOT.parent / "mysql.json"):
        if not path.exists():
            continue
        loaded = json.loads(path.read_text(encoding="utf-8"))
        if isinstance(loaded, dict):
            data = loaded
            break
    password = os.environ.get("MYSQL_PASSWORD")
    if password is None:
        password = str(data.get("password") or "")
    cfg = {
        "host": os.environ.get("MYSQL_HOST") or data.get("host") or "127.0.0.1",
        "port": int(os.environ.get("MYSQL_PORT") or data.get("port") or 3306),
        "user": os.environ.get("MYSQL_USER") or data.get("user") or "root",
        "password": password,
        "database": os.environ.get("MYSQL_DATABASE") or data.get("database") or "sogou_ads",
        "charset": data.get("charset") or "utf8mb4",
    }
    if not _DB_NAME_RE.match(str(cfg["database"])):
        raise RuntimeError(f"MySQL 库名不合法：{cfg['database']}")
    return cfg


def connect():
    global _schema_ready
    try:
        import pymysql
        from pymysql.cursors import DictCursor
    except ImportError as exc:
        raise RuntimeError("未安装 pymysql，请先执行：pip install pymysql") from exc
    cfg = load_mysql_config()
    server = pymysql.connect(
        host=cfg["host"],
        port=int(cfg["port"]),
        user=cfg["user"],
        password=cfg["password"],
        charset=cfg["charset"],
        autocommit=True,
    )
    try:
        with server.cursor() as cur:
            cur.execute(
                f"CREATE DATABASE IF NOT EXISTS `{cfg['database']}` "
                "DEFAULT CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci"
            )
    finally:
        server.close()
    conn = pymysql.connect(
        host=cfg["host"],
        port=int(cfg["port"]),
        user=cfg["user"],
        password=cfg["password"],
        database=cfg["database"],
        charset=cfg["charset"],
        autocommit=False,
        cursorclass=DictCursor,
    )
    if not _schema_ready:
        _ensure_schema(conn)
        _schema_ready = True
    return conn


def catalog_ready() -> bool:
    try:
        conn = connect()
    except Exception:
        return False
    conn.close()
    return True


def _sql_comment(text: str) -> str:
    return "'" + text.replace("\\", "\\\\").replace("'", "''") + "'"


# (列名, 类型, 注释)。建表和给已有表补注释共用这一份，避免两处写岔。
_CATALOG_TABLES = [
    {
        "name": "catalog_products",
        "comment": "产品名表，对应原 产品名.xlsx，一行一个产品",
        "columns": [
            ("id", "BIGINT NOT NULL AUTO_INCREMENT", "自增主键"),
            ("sort_order", "INT NOT NULL", "原表行顺序，列表和筛选都按这个排"),
            (
                "name",
                "VARCHAR(255) NOT NULL COLLATE utf8mb4_bin",
                "产品名，大小写敏感，对应「产品名」",
            ),
            (
                "name_key",
                "VARCHAR(255) NOT NULL COLLATE utf8mb4_bin",
                "产品名匹配键：去掉空格和 -_/ 后转小写，用来对上 config",
            ),
            ("bid", "VARCHAR(32) NOT NULL DEFAULT ''", "出价，对应「出价」"),
            (
                "status",
                "VARCHAR(32) NOT NULL DEFAULT ''",
                "上线开关：启用 / 禁用；首轮或后续轮次由「上线次数」区分",
            ),
            ("soft_id", "VARCHAR(64) NOT NULL DEFAULT ''", "软件号，对应「软件号」"),
            (
                "one_v_one_status",
                "VARCHAR(32) NOT NULL DEFAULT ''",
                "1v1图文状态：未上 / 已上 等，对应「1v1图文」",
            ),
            ("upload_count", "INT NOT NULL DEFAULT 0", "已完整上线轮次，对应「上线次数」"),
        ],
        "keys": """
            PRIMARY KEY (id),
            KEY ix_products_name (name),
            KEY ix_products_name_key (name_key, sort_order),
            KEY ix_products_status (status, upload_count, sort_order),
            KEY ix_products_one_v_one (one_v_one_status, sort_order)
        """,
    },
    {
        "name": "catalog_product_details",
        "comment": "产品详情，对应原 产品详情.xlsx。介绍只存文本，不建索引",
        "columns": [
            ("id", "BIGINT NOT NULL AUTO_INCREMENT", "自增主键"),
            ("sort_order", "INT NOT NULL", "原表行顺序"),
            (
                "raw_name",
                "VARCHAR(255) NOT NULL DEFAULT '' COLLATE utf8mb4_bin",
                "原始产品名，对应「原始产品名」",
            ),
            (
                "clean_name",
                "VARCHAR(255) NOT NULL DEFAULT '' COLLATE utf8mb4_bin",
                "清洗后产品名，对应「清洗后产品名」",
            ),
            (
                "raw_key",
                "VARCHAR(255) NOT NULL DEFAULT '' COLLATE utf8mb4_bin",
                "原始产品名匹配键：去掉空格和 -_/ 后转小写",
            ),
            (
                "clean_key",
                "VARCHAR(255) NOT NULL DEFAULT '' COLLATE utf8mb4_bin",
                "清洗后产品名匹配键：去掉空格和 -_/ 后转小写",
            ),
            ("keyword", "VARCHAR(255) NOT NULL DEFAULT ''", "关键词，对应「关键词」"),
            ("soft_id", "VARCHAR(64) NOT NULL DEFAULT ''", "软件id，对应「软件id」"),
            (
                "search_volume",
                "VARCHAR(32) NOT NULL DEFAULT ''",
                "月均搜索量，对应「月均搜索量」，按原表文本保存",
            ),
            ("intro", "TEXT NOT NULL", "软件介绍，对应「软件介绍」，长文本不建索引"),
        ],
        "keys": """
            PRIMARY KEY (id),
            KEY ix_details_raw_name (raw_name),
            KEY ix_details_clean_name (clean_name),
            KEY ix_details_raw_key (raw_key),
            KEY ix_details_clean_key (clean_key)
        """,
    },
    {
        "name": "catalog_configs",
        "comment": "投放配置，对应原 config.xlsx。每一轮计划单独一行",
        "columns": [
            ("id", "BIGINT NOT NULL AUTO_INCREMENT", "自增主键，同一产品多轮计划按插入顺序排"),
            ("seq", "INT NULL", "原表序号，对应「序号」"),
            (
                "product_name",
                "VARCHAR(255) NOT NULL DEFAULT '' COLLATE utf8mb4_bin",
                "产品名，对应「产品名」",
            ),
            (
                "name_key",
                "VARCHAR(255) NOT NULL DEFAULT '' COLLATE utf8mb4_bin",
                "产品名匹配键：去掉空格和 -_/ 后转小写",
            ),
            ("account", "VARCHAR(128) NOT NULL DEFAULT ''", "账户，对应「账户」"),
            (
                "plan",
                "VARCHAR(255) NOT NULL DEFAULT '' COLLATE utf8mb4_bin",
                "计划名，对应「计划」。空的时候业务侧用 {产品名}-cpc-1",
            ),
            ("cpc_seq", "INT NOT NULL DEFAULT 0", "计划名末尾 -cpc-N 的轮次；没有则是 0"),
            ("soft_id", "VARCHAR(64) NOT NULL DEFAULT ''", "软件号，对应「软件号」"),
            ("domain", "VARCHAR(255) NOT NULL DEFAULT ''", "域名，对应「域名」"),
            ("bid", "VARCHAR(32) NOT NULL DEFAULT ''", "出价，对应「出价」"),
            ("old_pid", "VARCHAR(32) NOT NULL DEFAULT ''", "旧 PID，对应「PID」"),
            ("new_pid", "VARCHAR(32) NOT NULL DEFAULT ''", "新 PID，对应「新PID」，拼进落地页"),
            (
                "bfsem_user_id",
                "VARCHAR(64) NOT NULL DEFAULT ''",
                "bfsemuserid，对应「bfsemuserid」",
            ),
            (
                "landing_url",
                "VARCHAR(1024) NOT NULL DEFAULT ''",
                "落地页链接，对应「落地页链接」。不是 https:// 开头的不会拿去投放",
            ),
            ("status", "VARCHAR(32) NOT NULL DEFAULT ''", "状态，对应「状态」"),
            ("countdown", "VARCHAR(64) NOT NULL DEFAULT ''", "倒计时，对应「倒计时」"),
            ("owner", "VARCHAR(64) NOT NULL DEFAULT ''", "责任人，对应「责任人」"),
            ("config_date", "VARCHAR(64) NOT NULL DEFAULT ''", "日期，对应「日期」，按原表文本保存"),
            ("note", "VARCHAR(512) NOT NULL DEFAULT ''", "备注，对应「备注」"),
        ],
        "keys": """
            PRIMARY KEY (id),
            KEY ix_configs_name_key (name_key, id),
            KEY ix_configs_name_plan (name_key, plan)
        """,
    },
    {
        "name": "catalog_pid_pool",
        "comment": "PID 池，对应原 PID管理.csv。领取「未用」的第一条后改成已用",
        "columns": [
            ("pid", "BIGINT NOT NULL", "PID 数值，主键"),
            ("status", "VARCHAR(16) NOT NULL", "使用状态：未用 / 已用"),
            ("sort_order", "INT NOT NULL", "原表顺序。领取未用 PID 时按这个取第一条"),
        ],
        "keys": """
            PRIMARY KEY (pid),
            KEY ix_pid_status_order (status, sort_order)
        """,
    },
]


def _column_ddl(name: str, definition: str, comment: str) -> str:
    return f"{name} {definition} COMMENT {_sql_comment(comment)}"


def _ensure_schema(conn) -> None:
    statements: list[str] = []
    for table in _CATALOG_TABLES:
        columns = ",\n            ".join(
            _column_ddl(name, definition, comment)
            for name, definition, comment in table["columns"]
        )
        statements.append(
            f"""
            CREATE TABLE IF NOT EXISTS {table["name"]} (
            {columns},
            {table["keys"]}
            ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci
              COMMENT={_sql_comment(table["comment"])}
            """
        )
        modifies = ",\n            ".join(
            "MODIFY COLUMN " + _column_ddl(name, definition, comment)
            for name, definition, comment in table["columns"]
        )
        statements.append(
            f"""
            ALTER TABLE {table["name"]}
              COMMENT={_sql_comment(table["comment"])},
            {modifies}
            """
        )
    with conn.cursor() as cur:
        for statement in statements:
            cur.execute(statement)
        # 旧状态分别表示「允许投放」和「已禁止投放」；保留已上线历史次数。
        cur.execute(
            """
            UPDATE catalog_products
            SET upload_count = GREATEST(upload_count, 1)
            WHERE status = '已上线'
            """
        )
        cur.execute(
            """
            UPDATE catalog_products
            SET status = '启用'
            WHERE status IN ('待上线', '已上线')
            """
        )
    conn.commit()


def _cell(row: dict, *names: str) -> str:
    for name in names:
        if name in row and str(row[name]).strip():
            return str(row[name]).strip()
    lower = {str(k).strip().lower(): v for k, v in row.items()}
    for name in names:
        value = lower.get(name.lower())
        if value is not None and str(value).strip():
            return str(value).strip()
    return ""


def _normalize_product_status(status: str, product: str = "") -> str:
    """兼容旧状态导入；360 系列按上线禁用名单保留禁用状态。"""
    if "360" in (product or ""):
        return "禁用"
    value = (status or "").strip()
    if value in {"启用", "待上线", "已上线"}:
        return "启用"
    return "禁用"


def _parse_seq(value: str) -> int | None:
    text = (value or "").strip()
    if not text:
        return None
    try:
        return int(float(text))
    except ValueError:
        return None


def _fetchall(sql: str, params: tuple = ()) -> list[dict]:
    conn = connect()
    try:
        with conn.cursor() as cur:
            cur.execute(sql, params)
            rows = list(cur.fetchall())
        conn.rollback()
        return rows
    finally:
        conn.close()


def replace_all(
    products: list[dict],
    details: list[dict],
    configs: list[dict],
    pids: list[dict],
) -> dict[str, int]:
    """整表替换。先删后插，包在一个事务里。"""
    conn = connect()
    try:
        with conn.cursor() as cur:
            cur.execute("DELETE FROM catalog_products")
            cur.execute("DELETE FROM catalog_product_details")
            cur.execute("DELETE FROM catalog_configs")
            cur.execute("DELETE FROM catalog_pid_pool")
            cur.executemany(
                """
                INSERT INTO catalog_products (
                    sort_order, name, name_key, bid, status, soft_id,
                    one_v_one_status, upload_count
                ) VALUES (%s, %s, %s, %s, %s, %s, %s, %s)
                """,
                [
                    (
                        i,
                        item["name"],
                        product_key(item["name"]),
                        item.get("bid") or "",
                        item.get("status") or "",
                        item.get("soft_id") or "",
                        item.get("one_v_one_status") or "",
                        int(item.get("upload_count") or 0),
                    )
                    for i, item in enumerate(products)
                    if (item.get("name") or "").strip()
                ],
            )
            cur.executemany(
                """
                INSERT INTO catalog_product_details (
                    sort_order, raw_name, clean_name, raw_key, clean_key,
                    keyword, soft_id, search_volume, intro
                ) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s)
                """,
                [
                    (
                        i,
                        item.get("raw_name") or "",
                        item.get("clean_name") or "",
                        product_key(item.get("raw_name") or ""),
                        product_key(item.get("clean_name") or ""),
                        item.get("keyword") or "",
                        item.get("soft_id") or "",
                        item.get("search_volume") or "",
                        item.get("intro") or "",
                    )
                    for i, item in enumerate(details)
                ],
            )
            cur.executemany(
                """
                INSERT INTO catalog_configs (
                    seq, product_name, name_key, account, plan, cpc_seq, soft_id,
                    domain, bid, old_pid, new_pid, bfsem_user_id, landing_url,
                    status, countdown, owner, config_date, note
                ) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                """,
                [
                    (
                        item.get("seq"),
                        item.get("product_name") or "",
                        product_key(item.get("product_name") or ""),
                        item.get("account") or "",
                        item.get("plan") or "",
                        plan_cpc_seq(item.get("plan") or ""),
                        item.get("soft_id") or "",
                        item.get("domain") or "",
                        item.get("bid") or "",
                        item.get("old_pid") or "",
                        item.get("new_pid") or "",
                        item.get("bfsem_user_id") or "",
                        item.get("landing_url") or "",
                        item.get("status") or "",
                        item.get("countdown") or "",
                        item.get("owner") or "",
                        item.get("config_date") or "",
                        item.get("note") or "",
                    )
                    for item in configs
                ],
            )
            cur.executemany(
                "INSERT INTO catalog_pid_pool (pid, status, sort_order) VALUES (%s, %s, %s)",
                [
                    (int(item["pid"]), item.get("status") or "", i)
                    for i, item in enumerate(pids)
                ],
            )
            cur.execute("SELECT COUNT(*) AS n FROM catalog_products")
            product_n = int(cur.fetchone()["n"])
            cur.execute("SELECT COUNT(*) AS n FROM catalog_product_details")
            detail_n = int(cur.fetchone()["n"])
            cur.execute("SELECT COUNT(*) AS n FROM catalog_configs")
            config_n = int(cur.fetchone()["n"])
            cur.execute("SELECT COUNT(*) AS n FROM catalog_pid_pool")
            pid_n = int(cur.fetchone()["n"])
        conn.commit()
        return {
            "products": product_n,
            "product_details": detail_n,
            "configs": config_n,
            "pid_pool": pid_n,
        }
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def load_config_rows() -> list[dict[str, str]]:
    rows = _fetchall(
        """
        SELECT seq, product_name, account, plan, soft_id, domain, bid,
               old_pid, new_pid, bfsem_user_id, landing_url, status,
               countdown, owner, config_date, note
        FROM catalog_configs
        ORDER BY id
        """
    )
    out: list[dict[str, str]] = []
    for row in rows:
        out.append(
            {
                "序号": "" if row["seq"] is None else str(row["seq"]),
                "产品名": row["product_name"] or "",
                "账户": row["account"] or "",
                "计划": row["plan"] or "",
                "软件号": row["soft_id"] or "",
                "域名": row["domain"] or "",
                "出价": row["bid"] or "",
                "PID": row["old_pid"] or "",
                "新PID": row["new_pid"] or "",
                "bfsemuserid": row["bfsem_user_id"] or "",
                "落地页链接": row["landing_url"] or "",
                "状态": row["status"] or "",
                "倒计时": row["countdown"] or "",
                "责任人": row["owner"] or "",
                "日期": row["config_date"] or "",
                "备注": row["note"] or "",
            }
        )
    return out


def list_config_plans(product: str) -> list[str]:
    product = (product or "").strip()
    key = product_key(product)
    if not key:
        return []
    rows = _fetchall(
        """
        SELECT product_name, plan
        FROM catalog_configs
        WHERE name_key = %s
        ORDER BY id
        """,
        (key,),
    )
    plans: list[str] = []
    for row in rows:
        name = (row["product_name"] or "").strip()
        if not name:
            continue
        plan = (row["plan"] or "").strip() or f"{name}-cpc-1"
        plans.append(plan)
    return plans


def count_unused_pids() -> int:
    rows = _fetchall(
        "SELECT COUNT(*) AS n FROM catalog_pid_pool WHERE status = '未用'"
    )
    return int(rows[0]["n"])


def _take_unused_pid(cur) -> str:
    cur.execute(
        """
        SELECT pid
        FROM catalog_pid_pool
        WHERE status = '未用'
        ORDER BY sort_order
        LIMIT 1
        FOR UPDATE
        """
    )
    row = cur.fetchone()
    if row is None:
        raise RuntimeError("PID 池没有可用（未用）的 PID")
    pid = int(row["pid"])
    cur.execute(
        """
        UPDATE catalog_pid_pool
        SET status = '已用'
        WHERE pid = %s AND status = '未用'
        """,
        (pid,),
    )
    if cur.rowcount != 1:
        raise RuntimeError(f"PID {pid} 领取失败")
    return str(pid)


def allocate_unused_pid() -> str:
    """按原表顺序取第一条未用 PID，并立刻标成已用。"""
    conn = connect()
    try:
        with conn.cursor() as cur:
            pid = _take_unused_pid(cur)
        conn.commit()
        return pid
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def load_product_meta(product: str) -> dict[str, str] | None:
    product = (product or "").strip()
    if not product:
        return None
    rows = _fetchall(
        """
        SELECT name, bid, soft_id
        FROM catalog_products
        WHERE name = %s
        ORDER BY sort_order
        LIMIT 1
        """,
        (product,),
    )
    if not rows:
        return None
    row = rows[0]
    soft = (row["soft_id"] or "").strip()
    if soft.endswith(".0"):
        try:
            soft = str(int(float(soft)))
        except ValueError:
            pass
    return {"产品名": row["name"], "出价": row["bid"] or "", "软件号": soft}


def load_product_detail_rows() -> list[dict[str, str]]:
    rows = _fetchall(
        """
        SELECT raw_name, clean_name, keyword, soft_id, search_volume, intro
        FROM catalog_product_details
        ORDER BY sort_order
        """
    )
    return [
        {
            "原始产品名": row["raw_name"] or "",
            "清洗后产品名": row["clean_name"] or "",
            "关键词": row["keyword"] or "",
            "软件id": row["soft_id"] or "",
            "月均搜索量": row["search_volume"] or "",
            "软件介绍": row["intro"] or "",
        }
        for row in rows
    ]


def _status_field(column: str | None) -> str | None:
    col = (column or "").strip()
    if not col or col.lower() in {"状态", "status", "state"}:
        return "status"
    folded = col.lower().replace(" ", "").replace(":", "")
    if "1v1" in folded:
        return "one_v_one_status"
    if col in {"上线次数", "上线轮次"}:
        return "upload_count"
    return None


def load_product_list(
    status_filter: str | None = None,
    status_column: str | None = None,
    min_upload_count: int | None = None,
    max_upload_count: int | None = None,
    exclude_statuses: tuple[str, ...] | list[str] | None = None,
) -> list[str]:
    from data_loader import _row_passes_product_filters

    wanted = (status_filter or "").strip()
    # 兼容旧调用方：旧状态转为启用开关，并按上线次数还原轮次语义。
    if wanted == "待上线":
        wanted = "启用"
        if max_upload_count is None:
            max_upload_count = 0
    elif wanted == "已上线":
        wanted = "启用"
        if min_upload_count is None:
            min_upload_count = 1
    column = (status_column or "").strip()
    field = _status_field(column or None)
    if wanted and column and field is None:
        return []
    if field is None:
        field = "status"
    if field not in _STATUS_FIELDS:
        return []

    where: list[str] = []
    params: list[object] = []
    if wanted and field == "status" and wanted not in {"未上", "未上线", "待上", "已上", "以上"}:
        where.append("status = %s")
        params.append(wanted)
    elif wanted and field == "one_v_one_status" and wanted in {"未上", "未上线", "待上"}:
        where.append("one_v_one_status IN ('未上', '未上线', '待上')")
    elif wanted and field == "one_v_one_status" and wanted in {"已上", "已上线", "以上"}:
        where.append("one_v_one_status IN ('已上', '已上线', '以上')")
    elif wanted and field == "upload_count":
        where.append("CAST(upload_count AS CHAR) = %s")
        params.append(wanted)
    if min_upload_count is not None:
        where.append("upload_count >= %s")
        params.append(int(min_upload_count))
    if max_upload_count is not None:
        where.append("upload_count <= %s")
        params.append(int(max_upload_count))
    exclude = {str(s).strip() for s in (exclude_statuses or []) if str(s).strip()}
    if exclude and field == "status":
        marks = ",".join(["%s"] * len(exclude))
        where.append(f"status NOT IN ({marks})")
        params.extend(sorted(exclude))

    sql = "SELECT name, status, one_v_one_status, upload_count FROM catalog_products"
    if where:
        sql += " WHERE " + " AND ".join(where)
    sql += " ORDER BY sort_order"
    rows = _fetchall(sql, tuple(params))

    status_idx = 0 if wanted else None
    names: list[str] = []
    for row in rows:
        name = (row["name"] or "").strip()
        if not name or name.isdigit():
            continue
        if field == "one_v_one_status":
            status = row["one_v_one_status"] or ""
        elif field == "upload_count":
            status = str(row["upload_count"])
        else:
            status = row["status"] or ""
        if not _row_passes_product_filters(
            status,
            int(row["upload_count"] or 0),
            wanted,
            status_idx,
            exclude,
            min_upload_count,
            max_upload_count,
        ):
            continue
        names.append(name)
    return names


def load_upload_counts() -> dict[str, int]:
    rows = _fetchall(
        "SELECT name, upload_count FROM catalog_products ORDER BY sort_order"
    )
    out: dict[str, int] = {}
    for row in rows:
        name = (row["name"] or "").strip()
        if not name or name.isdigit():
            continue
        out[name] = int(row["upload_count"] or 0)
    return out


def mark_product_status(
    product: str,
    new_status: str,
    from_status: str | None = "启用",
    column: str | None = None,
    from_statuses: tuple[str, ...] | list[str] | None = None,
) -> bool:
    from data_loader import _from_status_allowed, _status_value_matches
    from data_loader import product_key as _key

    product = (product or "").strip()
    new_status = (new_status or "").strip()
    if not product or not new_status:
        return False
    field = _status_field(column)
    if field not in _STATUS_FIELDS:
        return False
    if field == "status":
        new_status = _normalize_product_status(new_status)
        if from_status in {"待上线", "已上线"}:
            from_status = "启用"
        if from_statuses is not None:
            from_statuses = tuple(
                _normalize_product_status(status) for status in from_statuses
            )
    allowed = _from_status_allowed(from_status, from_statuses)
    conn = connect()
    try:
        with conn.cursor() as cur:
            cur.execute(
                f"""
                SELECT id, {field} AS current_value
                FROM catalog_products
                WHERE name_key = %s
                ORDER BY sort_order
                """,
                (_key(product),),
            )
            rows = cur.fetchall()
            updated = False
            for row in rows:
                old = "" if row["current_value"] is None else str(row["current_value"]).strip()
                if field == "upload_count":
                    old = str(int(row["current_value"] or 0))
                if old == new_status or _status_value_matches(old, new_status):
                    continue
                if allowed and old and old not in allowed:
                    continue
                stored: object = new_status
                if field == "upload_count":
                    try:
                        stored = int(float(new_status))
                    except ValueError:
                        continue
                cur.execute(
                    f"UPDATE catalog_products SET {field} = %s WHERE id = %s",
                    (stored, row["id"]),
                )
                updated = True
        if updated:
            conn.commit()
            return True
        conn.rollback()
        return False
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def ensure_product_column(title: str = "1v1图文") -> str | None:
    title = (title or "").strip()
    if not title:
        return None
    return title


def ensure_upload_count_column(uploaded_plans: set[str] | None = None) -> str:
    from data_loader import infer_upload_count

    conn = connect()
    try:
        with conn.cursor() as cur:
            cur.execute(
                "SELECT id, name, status, upload_count FROM catalog_products ORDER BY sort_order"
            )
            for row in cur.fetchall():
                name = (row["name"] or "").strip()
                if not name or name.isdigit():
                    continue
                current = int(row["upload_count"] or 0)
                inferred = infer_upload_count(name, row["status"] or "", uploaded_plans)
                target = max(current, inferred)
                if target != current:
                    cur.execute(
                        "UPDATE catalog_products SET upload_count = %s WHERE id = %s",
                        (target, row["id"]),
                    )
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()
    return "上线次数"


def record_product_round_success(product: str, plan: str = "") -> tuple[bool, int]:
    from data_loader import product_key as _key

    product = (product or "").strip()
    seq = plan_cpc_seq(plan) or 1
    if not product:
        return False, seq
    conn = connect()
    try:
        with conn.cursor() as cur:
            cur.execute(
                """
                SELECT id, upload_count
                FROM catalog_products
                WHERE name_key = %s
                ORDER BY sort_order
                """,
                (_key(product),),
            )
            rows = cur.fetchall()
            if not rows:
                conn.rollback()
                return False, seq
            updated = False
            new_count = seq
            for row in rows:
                old_count = int(row["upload_count"] or 0)
                target = max(old_count, seq)
                new_count = max(new_count, target)
                if target != old_count:
                    cur.execute(
                        """
                        UPDATE catalog_products
                        SET upload_count = %s
                        WHERE id = %s
                        """,
                        (target, row["id"]),
                    )
                    updated = True
        conn.commit()
        return updated, new_count
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def ensure_config_for_product(
    product: str,
    domain: str = "software.weyoung-4.cn",
) -> dict[str, str] | None:
    from data_loader import build_landing_url, load_config

    product = (product or "").strip()
    if not product:
        return None
    existing = load_config(Path("."))
    if any(
        (row.get("产品名") or "").strip() == product
        and (row.get("落地页链接") or row.get("新PID") or "")
        for row in existing
    ):
        return None
    meta = load_product_meta(product)
    if not meta or not meta.get("软件号"):
        return None

    conn = connect()
    try:
        with conn.cursor() as cur:
            cur.execute("SELECT MAX(seq) AS n FROM catalog_configs")
            max_seq = cur.fetchone()["n"] or 0
            cur.execute(
                """
                SELECT owner FROM catalog_configs
                WHERE owner != ''
                ORDER BY id
                LIMIT 1
                """
            )
            owner_row = cur.fetchone()
            owner = (owner_row["owner"] or "") if owner_row else ""
            new_pid = _take_unused_pid(cur)
            domain_val = (domain or "").strip()
            landing = build_landing_url(domain_val, meta["软件号"], new_pid)
            plan = f"{product}-cpc-1"
            bid = meta.get("出价") or ""
            cur.execute(
                """
                INSERT INTO catalog_configs (
                    seq, product_name, name_key, plan, cpc_seq, soft_id, domain,
                    bid, new_pid, landing_url, owner
                ) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                """,
                (
                    int(max_seq) + 1,
                    product,
                    product_key(product),
                    plan,
                    1,
                    meta["软件号"],
                    domain_val,
                    bid,
                    new_pid,
                    landing,
                    owner,
                ),
            )
        conn.commit()
        return {
            "产品名": product,
            "计划": plan,
            "落地页链接": landing,
            "域名": domain_val,
            "软件号": meta["软件号"],
            "新PID": new_pid,
            "出价": bid,
        }
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def update_config_plan(product: str, new_plan: str) -> dict[str, str] | None:
    from data_loader import replace_landing_channel

    product = (product or "").strip()
    new_plan = (new_plan or "").strip()
    if not product or not new_plan:
        return None
    conn = connect()
    try:
        with conn.cursor() as cur:
            cur.execute(
                """
                SELECT product_name, plan, landing_url, bid, soft_id, domain, owner
                FROM catalog_configs
                WHERE name_key = %s
                ORDER BY id
                """,
                (product_key(product),),
            )
            rows = cur.fetchall()
            src = None
            for row in rows:
                if (row["product_name"] or "").strip() != product:
                    continue
                if (row["plan"] or "").strip() == new_plan:
                    conn.rollback()
                    return None
                if src is None:
                    src = row
            if src is None:
                conn.rollback()
                return None
            cur.execute("SELECT MAX(seq) AS n FROM catalog_configs")
            max_seq = cur.fetchone()["n"] or 0
            new_pid = _take_unused_pid(cur)
            landing = replace_landing_channel(src["landing_url"] or "", new_pid)
            cur.execute(
                """
                INSERT INTO catalog_configs (
                    seq, product_name, name_key, plan, cpc_seq, soft_id, domain,
                    bid, new_pid, landing_url, owner
                ) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                """,
                (
                    int(max_seq) + 1,
                    product,
                    product_key(product),
                    new_plan,
                    plan_cpc_seq(new_plan),
                    src["soft_id"] or "",
                    src["domain"] or "",
                    src["bid"] or "",
                    new_pid,
                    landing,
                    src["owner"] or "",
                ),
            )
        conn.commit()
        return {"计划": new_plan, "新PID": new_pid, "落地页链接": landing}
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def rows_from_xlsx_records(kind: str, records: list[dict[str, str]]) -> list[dict]:
    """把 read_xlsx_rows → rows_to_dicts 的结果收成入库行。"""
    if kind == "products":
        items = []
        for row in records:
            name = _cell(row, "产品名", "产品", "product")
            if not name or name.isdigit():
                continue
            count = _parse_seq(_cell(row, "上线次数", "上线轮次")) or 0
            source_status = _cell(row, "状态", "status", "state")
            if source_status == "已上线":
                count = max(count, 1)
            items.append(
                {
                    "name": name,
                    "bid": _cell(row, "出价", "价格", "CPC出价", "cpc"),
                    "status": _normalize_product_status(source_status, name),
                    "soft_id": _cell(row, "软件号", "软件id", "softid"),
                    "one_v_one_status": _cell(row, "1v1图文", "1:1图文", "1v1"),
                    "upload_count": count,
                }
            )
        return items
    if kind == "details":
        items = []
        for row in records:
            items.append(
                {
                    "raw_name": _cell(row, "原始产品名", "产品名", "产品"),
                    "clean_name": _cell(row, "清洗后产品名", "清洗产品名"),
                    "keyword": _cell(row, "关键词", "keyword"),
                    "soft_id": _cell(row, "软件id", "软件ID", "softid"),
                    "search_volume": _cell(row, "月均搜索量", "搜索量"),
                    "intro": _cell(row, "软件介绍", "介绍", "描述"),
                }
            )
        return items
    if kind == "configs":
        items = []
        for row in records:
            items.append(
                {
                    "seq": _parse_seq(_cell(row, "序号", "id", "编号")),
                    "product_name": _cell(row, "产品名", "产品", "product"),
                    "account": _cell(row, "账户"),
                    "plan": _cell(row, "计划", "推广计划", "计划名"),
                    "soft_id": _cell(row, "软件号", "软件id", "softid"),
                    "domain": _cell(row, "域名", "domain"),
                    "bid": _cell(row, "出价", "价格", "CPC出价", "cpc"),
                    "old_pid": _cell(row, "PID"),
                    "new_pid": _cell(row, "新PID", "新pid"),
                    "bfsem_user_id": _cell(row, "bfsemuserid"),
                    "landing_url": _cell(row, "落地页链接", "落地页", "url", "链接"),
                    "status": _cell(row, "状态", "status"),
                    "countdown": _cell(row, "倒计时"),
                    "owner": _cell(row, "责任人", "负责人"),
                    "config_date": _cell(row, "日期"),
                    "note": _cell(row, "备注"),
                }
            )
        return items
    raise ValueError(kind)
