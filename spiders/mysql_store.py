# -*- coding: utf-8 -*-
"""把搜狗前台广告写入本地 MySQL。CSV 仍会写；有 mysql.json 或 --mysql 才入库。"""
from __future__ import annotations

import csv
import hashlib
import json
import os
import re
from datetime import datetime
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parent.parent
CONFIG_PATH = ROOT / "mysql.json"

_DB_NAME_RE = re.compile(r"^[A-Za-z0-9_]+$")


def load_mysql_config(
    *,
    enabled: bool | None = None,
    host: str = "",
    port: int = 0,
    user: str = "",
    password: str = "",
    database: str = "",
) -> dict[str, Any] | None:
    """CLI > 环境变量 > mysql.json。enabled=False 强制关闭；文件存在则默认开启。"""
    if enabled is False:
        return None
    data: dict[str, Any] = {}
    if CONFIG_PATH.exists():
        try:
            data = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
        except Exception as exc:
            raise RuntimeError(f"mysql.json 读失败：{exc}") from exc
        if not isinstance(data, dict):
            data = {}
    cfg = {
        "host": host or os.environ.get("MYSQL_HOST") or data.get("host") or "127.0.0.1",
        "port": int(port or os.environ.get("MYSQL_PORT") or data.get("port") or 3306),
        "user": user or os.environ.get("MYSQL_USER") or data.get("user") or "root",
        "password": (
            password
            if password != ""
            else os.environ.get("MYSQL_PASSWORD")
            if os.environ.get("MYSQL_PASSWORD") is not None
            else str(data.get("password") or "")
        ),
        "database": database
        or os.environ.get("MYSQL_DATABASE")
        or data.get("database")
        or "sogou_ads",
        "charset": data.get("charset") or "utf8mb4",
    }
    want = enabled is True or CONFIG_PATH.exists() or bool(
        os.environ.get("MYSQL_HOST") or os.environ.get("MYSQL_USER")
    )
    if not want:
        return None
    db = str(cfg["database"])
    if not _DB_NAME_RE.match(db):
        raise RuntimeError(f"MySQL 库名不合法：{db}（只用字母数字下划线）")
    return cfg


def _connect(cfg: dict[str, Any], with_db: bool = True):
    try:
        import pymysql
    except ImportError as exc:
        raise RuntimeError("未安装 pymysql，请先执行：pip install pymysql") from exc
    kwargs: dict[str, Any] = {
        "host": cfg["host"],
        "port": int(cfg["port"]),
        "user": cfg["user"],
        "password": cfg["password"],
        "charset": cfg.get("charset") or "utf8mb4",
        "autocommit": False,
    }
    if with_db:
        kwargs["database"] = cfg["database"]
    return pymysql.connect(**kwargs)


def _yes(value: Any) -> int:
    return 1 if str(value or "").strip() == "是" else 0


def _page(value: Any) -> int:
    try:
        return max(1, int(value or 1))
    except (TypeError, ValueError):
        return 1


def row_hash(row: dict[str, Any]) -> str:
    parts = [
        str(row.get("产品名") or ""),
        str(row.get("搜索词") or ""),
        str(_page(row.get("页码"))),
        str(row.get("创意标题") or ""),
        str(row.get("创意描述") or ""),
        str(row.get("公司") or ""),
        str(row.get("短子链") or ""),
        str(row.get("长子链") or ""),
        str(row.get("广告落地页") or ""),
    ]
    return hashlib.sha1("|".join(parts).encode("utf-8")).hexdigest()


def _parse_1v1(raw: str) -> list[dict[str, str]]:
    items: list[dict[str, str]] = []
    for part in (raw or "").split(";;"):
        part = part.strip()
        if not part:
            continue
        bits = part.split("|||")
        items.append(
            {
                "文案": bits[0] if bits else "",
                "图片地址": bits[1] if len(bits) > 1 else "",
                "本地图片": bits[2] if len(bits) > 2 else "",
            }
        )
    return items


def ensure_schema(cfg: dict[str, Any]) -> None:
    db = cfg["database"]
    conn = _connect(cfg, with_db=False)
    try:
        with conn.cursor() as cur:
            cur.execute(
                f"CREATE DATABASE IF NOT EXISTS `{db}` "
                "DEFAULT CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci"
            )
        conn.commit()
    finally:
        conn.close()

    conn = _connect(cfg, with_db=True)
    try:
        with conn.cursor() as cur:
            cur.execute(
                """
                CREATE TABLE IF NOT EXISTS sogou_ads (
                  id BIGINT AUTO_INCREMENT PRIMARY KEY COMMENT '自增主键',
                  batch_id VARCHAR(32) NOT NULL COMMENT '爬取批次号，对应输出文件时间戳',
                  `产品名` VARCHAR(128) NOT NULL COMMENT '投放产品名',
                  `搜索词` VARCHAR(255) NOT NULL COMMENT '搜狗搜索词（词配置.csv 替换后）',
                  `页码` INT NOT NULL DEFAULT 1 COMMENT '搜索结果页码',
                  `创意标题` VARCHAR(512) NOT NULL DEFAULT '' COMMENT '广告标题；空标题不入库',
                  `创意描述` TEXT COMMENT '广告描述文案',
                  `公司` VARCHAR(255) NOT NULL DEFAULT '' COMMENT '广告主/公司名',
                  `短子链` TEXT COMMENT '前台短子链；入库，暂不上投放',
                  `长子链` TEXT COMMENT '前台长子链；入库，暂不上投放',
                  `1v1图文` TEXT COMMENT '1v1图文：文案|||图片地址|||本地路径，多条用 ;; 分隔',
                  `广告落地页` TEXT COMMENT '前台广告落地页 URL',
                  `我方落地页` TEXT COMMENT '本产品投放落地页，来自 config.xlsx',
                  `图片地址` TEXT COMMENT '前台图片原始 URL；异品只记 URL 不下载',
                  `本地图片` TEXT COMMENT '本地下载后的图片路径',
                  `同名` TINYINT(1) NOT NULL DEFAULT 0 COMMENT '是否同名广告：1=是 0=否',
                  `可用物料` TINYINT(1) NOT NULL DEFAULT 0 COMMENT '是否可作上线物料：1=是 0=否（异品/竞品只记文案）',
                  row_hash CHAR(40) NOT NULL COMMENT '去重哈希（产品名+搜索词+页码+标题+描述+公司+子链+落地页）',
                  crawled_at DATETIME NOT NULL COMMENT '入库或更新时间',
                  UNIQUE KEY uk_row_hash (row_hash),
                  KEY idx_product (`产品名`, `可用物料`),
                  KEY idx_batch (batch_id)
                ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COMMENT='搜狗前台广告主表，每条广告一行'
                """
            )
            cur.execute(
                """
                ALTER TABLE sogou_ads
                  COMMENT='搜狗前台广告主表，每条广告一行',
                  MODIFY COLUMN id BIGINT NOT NULL AUTO_INCREMENT COMMENT '自增主键',
                  MODIFY COLUMN batch_id VARCHAR(32) NOT NULL COMMENT '爬取批次号，对应输出文件时间戳',
                  MODIFY COLUMN `产品名` VARCHAR(128) NOT NULL COMMENT '投放产品名',
                  MODIFY COLUMN `搜索词` VARCHAR(255) NOT NULL COMMENT '搜狗搜索词（词配置.csv 替换后）',
                  MODIFY COLUMN `页码` INT NOT NULL DEFAULT 1 COMMENT '搜索结果页码',
                  MODIFY COLUMN `创意标题` VARCHAR(512) NOT NULL DEFAULT '' COMMENT '广告标题；空标题不入库',
                  MODIFY COLUMN `创意描述` TEXT COMMENT '广告描述文案',
                  MODIFY COLUMN `公司` VARCHAR(255) NOT NULL DEFAULT '' COMMENT '广告主/公司名',
                  MODIFY COLUMN `短子链` TEXT COMMENT '前台短子链；入库，暂不上投放',
                  MODIFY COLUMN `长子链` TEXT COMMENT '前台长子链；入库，暂不上投放',
                  MODIFY COLUMN `1v1图文` TEXT COMMENT '1v1图文：文案|||图片地址|||本地路径，多条用 ;; 分隔',
                  MODIFY COLUMN `广告落地页` TEXT COMMENT '前台广告落地页 URL',
                  MODIFY COLUMN `我方落地页` TEXT COMMENT '本产品投放落地页，来自 config.xlsx',
                  MODIFY COLUMN `图片地址` TEXT COMMENT '前台图片原始 URL；异品只记 URL 不下载',
                  MODIFY COLUMN `本地图片` TEXT COMMENT '本地下载后的图片路径',
                  MODIFY COLUMN `同名` TINYINT(1) NOT NULL DEFAULT 0 COMMENT '是否同名广告：1=是 0=否',
                  MODIFY COLUMN `可用物料` TINYINT(1) NOT NULL DEFAULT 0 COMMENT '是否可作上线物料：1=是 0=否（异品/竞品只记文案）',
                  MODIFY COLUMN row_hash CHAR(40) NOT NULL COMMENT '去重哈希（产品名+搜索词+页码+标题+描述+公司+子链+落地页）',
                  MODIFY COLUMN crawled_at DATETIME NOT NULL COMMENT '入库或更新时间'
                """
            )
            cur.execute(
                """
                CREATE TABLE IF NOT EXISTS sogou_ads_1v1 (
                  id BIGINT AUTO_INCREMENT PRIMARY KEY COMMENT '自增主键',
                  row_hash CHAR(40) NOT NULL COMMENT '对应主表 sogou_ads.row_hash，一条广告下的多条 1v1',
                  item_hash CHAR(40) NOT NULL COMMENT '去重哈希：父行哈希 + 文案 + 图片地址',
                  `产品名` VARCHAR(128) NOT NULL COMMENT '投放产品名',
                  `搜索词` VARCHAR(255) NOT NULL COMMENT '搜狗搜索词（词配置.csv 替换后）',
                  `页码` INT NOT NULL DEFAULT 1 COMMENT '搜索结果页码',
                  `1v1文案` VARCHAR(255) NOT NULL DEFAULT '' COMMENT '1v1 图文文案',
                  `图片地址` TEXT COMMENT '前台图片原始 URL',
                  `本地图片` TEXT COMMENT '本地下载后的图片路径',
                  `同名` TINYINT(1) NOT NULL DEFAULT 0 COMMENT '是否同名广告：1=是 0=否',
                  `可用物料` TINYINT(1) NOT NULL DEFAULT 0 COMMENT '是否可作上线物料：1=是 0=否',
                  crawled_at DATETIME NOT NULL COMMENT '入库或更新时间',
                  UNIQUE KEY uk_item (item_hash),
                  KEY idx_product (`产品名`, `可用物料`),
                  KEY idx_row (row_hash)
                ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COMMENT='搜狗前台 1v1 图文明细，一条图文一行'
                """
            )
            cur.execute(
                """
                ALTER TABLE sogou_ads_1v1
                  COMMENT='搜狗前台 1v1 图文明细，一条图文一行',
                  MODIFY COLUMN id BIGINT NOT NULL AUTO_INCREMENT COMMENT '自增主键',
                  MODIFY COLUMN row_hash CHAR(40) NOT NULL COMMENT '对应主表 sogou_ads.row_hash，一条广告下的多条 1v1',
                  MODIFY COLUMN item_hash CHAR(40) NOT NULL COMMENT '去重哈希：父行哈希 + 文案 + 图片地址',
                  MODIFY COLUMN `产品名` VARCHAR(128) NOT NULL COMMENT '投放产品名',
                  MODIFY COLUMN `搜索词` VARCHAR(255) NOT NULL COMMENT '搜狗搜索词（词配置.csv 替换后）',
                  MODIFY COLUMN `页码` INT NOT NULL DEFAULT 1 COMMENT '搜索结果页码',
                  MODIFY COLUMN `1v1文案` VARCHAR(255) NOT NULL DEFAULT '' COMMENT '1v1 图文文案',
                  MODIFY COLUMN `图片地址` TEXT COMMENT '前台图片原始 URL',
                  MODIFY COLUMN `本地图片` TEXT COMMENT '本地下载后的图片路径',
                  MODIFY COLUMN `同名` TINYINT(1) NOT NULL DEFAULT 0 COMMENT '是否同名广告：1=是 0=否',
                  MODIFY COLUMN `可用物料` TINYINT(1) NOT NULL DEFAULT 0 COMMENT '是否可作上线物料：1=是 0=否',
                  MODIFY COLUMN crawled_at DATETIME NOT NULL COMMENT '入库或更新时间'
                """
            )
        conn.commit()
    finally:
        conn.close()


_IN_CHUNK = 500


def _existing_keys(cur, table: str, column: str, values: list[str]) -> set[str]:
    found: set[str] = set()
    if not values:
        return found
    for i in range(0, len(values), _IN_CHUNK):
        chunk = values[i : i + _IN_CHUNK]
        cur.execute(
            f"SELECT `{column}` FROM {table} WHERE `{column}` IN ({','.join(['%s'] * len(chunk))})",
            chunk,
        )
        found.update(str(r[0]) for r in cur.fetchall())
    return found


def save_ads_to_mysql(
    rows: list[dict[str, Any]],
    batch_id: str,
    cfg: dict[str, Any],
) -> int:
    usable_rows = [r for r in rows if str(r.get("创意标题") or "").strip()]
    if not usable_rows:
        return 0
    ensure_schema(cfg)
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    conn = _connect(cfg, with_db=True)
    written = 0
    try:
        with conn.cursor() as cur:
            hashes = [row_hash(row) for row in usable_rows]
            existing_ads = _existing_keys(cur, "sogou_ads", "row_hash", hashes)
            for row, digest in zip(usable_rows, hashes):
                product = str(row.get("产品名") or "")
                keyword = str(row.get("搜索词") or "")
                page_no = _page(row.get("页码"))
                title = str(row.get("创意标题") or "")
                desc = str(row.get("创意描述") or "")
                company = str(row.get("公司") or "")
                shorts = str(row.get("短子链") or "")
                longs = str(row.get("长子链") or "")
                one_v_one = str(row.get("1v1图文") or "")
                ad_landing = str(row.get("广告落地页") or "")
                own_landing = str(row.get("我方落地页") or "")
                img_urls = str(row.get("图片地址") or "")
                img_local = str(row.get("本地图片") or "")
                same_name = _yes(row.get("同名"))
                usable = _yes(row.get("可用物料"))
                if digest in existing_ads:
                    # 已有行只 UPDATE，避免 INSERT ON DUPLICATE 吞掉自增 id
                    cur.execute(
                        """
                        UPDATE sogou_ads SET
                          batch_id=%s, `产品名`=%s, `搜索词`=%s, `页码`=%s,
                          `创意标题`=%s, `创意描述`=%s, `公司`=%s,
                          `短子链`=%s, `长子链`=%s, `1v1图文`=%s,
                          `广告落地页`=%s, `我方落地页`=%s,
                          `图片地址`=%s, `本地图片`=%s, `同名`=%s, `可用物料`=%s,
                          crawled_at=%s
                        WHERE row_hash=%s
                        """,
                        (
                            batch_id, product, keyword, page_no, title, desc, company,
                            shorts, longs, one_v_one, ad_landing, own_landing,
                            img_urls, img_local, same_name, usable, now, digest,
                        ),
                    )
                else:
                    cur.execute(
                        """
                        INSERT INTO sogou_ads (
                          batch_id, `产品名`, `搜索词`, `页码`, `创意标题`, `创意描述`, `公司`,
                          `短子链`, `长子链`, `1v1图文`, `广告落地页`, `我方落地页`,
                          `图片地址`, `本地图片`, `同名`, `可用物料`, row_hash, crawled_at
                        ) VALUES (
                          %s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s
                        )
                        """,
                        (
                            batch_id, product, keyword, page_no, title, desc, company,
                            shorts, longs, one_v_one, ad_landing, own_landing,
                            img_urls, img_local, same_name, usable, digest, now,
                        ),
                    )
                    existing_ads.add(digest)
                written += 1

            desired_1v1: list[tuple[Any, ...]] = []
            item_hashes: list[str] = []
            for row, digest in zip(usable_rows, hashes):
                items = row.get("_1v1") or _parse_1v1(str(row.get("1v1图文") or ""))
                for item in items:
                    copy = str(item.get("文案") or "")
                    url = str(item.get("图片地址") or "")
                    local = str(item.get("本地图片") or "")
                    if not copy and not url:
                        continue
                    item_hash = hashlib.sha1(
                        f"{digest}|{copy}|{url}".encode("utf-8")
                    ).hexdigest()
                    item_hashes.append(item_hash)
                    desired_1v1.append(
                        (
                            digest,
                            item_hash,
                            str(row.get("产品名") or ""),
                            str(row.get("搜索词") or ""),
                            _page(row.get("页码")),
                            copy,
                            url,
                            local,
                            _yes(row.get("同名")),
                            _yes(row.get("可用物料")),
                            now,
                        )
                    )
            existing_items = _existing_keys(cur, "sogou_ads_1v1", "item_hash", item_hashes)
            for payload in desired_1v1:
                item_hash = str(payload[1])
                if item_hash in existing_items:
                    cur.execute(
                        """
                        UPDATE sogou_ads_1v1 SET
                          `本地图片`=%s, `同名`=%s, `可用物料`=%s, crawled_at=%s
                        WHERE item_hash=%s
                        """,
                        (payload[7], payload[8], payload[9], payload[10], item_hash),
                    )
                else:
                    cur.execute(
                        """
                        INSERT INTO sogou_ads_1v1 (
                          row_hash, item_hash, `产品名`, `搜索词`, `页码`,
                          `1v1文案`, `图片地址`, `本地图片`, `同名`, `可用物料`, crawled_at
                        ) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
                        """,
                        payload,
                    )
                    existing_items.add(item_hash)
            # 只删本次父行下已经不存在的 1v1，整表重插会把 id 全部打乱
            if hashes:
                keep = set(item_hashes)
                stale: list[str] = []
                for i in range(0, len(hashes), _IN_CHUNK):
                    chunk = hashes[i : i + _IN_CHUNK]
                    cur.execute(
                        f"SELECT item_hash FROM sogou_ads_1v1 WHERE row_hash IN ({','.join(['%s'] * len(chunk))})",
                        chunk,
                    )
                    stale.extend(
                        str(r[0]) for r in cur.fetchall() if str(r[0]) not in keep
                    )
                for i in range(0, len(stale), _IN_CHUNK):
                    gone = stale[i : i + _IN_CHUNK]
                    cur.execute(
                        f"DELETE FROM sogou_ads_1v1 WHERE item_hash IN ({','.join(['%s'] * len(gone))})",
                        gone,
                    )
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()
    return written


def load_completed_jobs(cfg: dict[str, Any], pages: int) -> set[tuple[str, str]]:
    """已抓够指定页数的 (产品名, 搜索词)，用来续跑跳过。"""
    need = max(1, int(pages or 1))
    ensure_schema(cfg)
    conn = _connect(cfg, with_db=True)
    try:
        with conn.cursor() as cur:
            cur.execute(
                """
                SELECT `产品名`, `搜索词`, COUNT(DISTINCT `页码`) AS n
                FROM sogou_ads
                GROUP BY `产品名`, `搜索词`
                HAVING n >= %s
                """,
                (need,),
            )
            return {(str(a or ""), str(b or "")) for a, b, _n in cur.fetchall()}
    finally:
        conn.close()


def import_ads_csv(csv_path: Path, cfg: dict[str, Any], one_csv: Path | None = None) -> int:
    csv_path = Path(csv_path)
    if not csv_path.exists():
        raise FileNotFoundError(f"找不到 CSV：{csv_path}")
    with csv_path.open(encoding="utf-8-sig", newline="") as f:
        rows = list(csv.DictReader(f))
    ones_by_key: dict[tuple[str, str, str], list[dict[str, str]]] = {}
    if one_csv and Path(one_csv).exists():
        with Path(one_csv).open(encoding="utf-8-sig", newline="") as f:
            for item in csv.DictReader(f):
                key = (
                    str(item.get("产品名") or ""),
                    str(item.get("搜索词") or ""),
                    str(item.get("页码") or ""),
                )
                ones_by_key.setdefault(key, []).append(
                    {
                        "文案": item.get("1v1文案") or "",
                        "图片地址": item.get("图片地址") or "",
                        "本地图片": item.get("本地图片") or "",
                    }
                )
    for row in rows:
        key = (
            str(row.get("产品名") or ""),
            str(row.get("搜索词") or ""),
            str(row.get("页码") or ""),
        )
        if key in ones_by_key and not row.get("_1v1"):
            row["_1v1"] = ones_by_key[key]
    stamp = csv_path.stem.replace("sogou_ads_", "") or datetime.now().strftime("%Y%m%d_%H%M%S")
    return save_ads_to_mysql(rows, stamp, cfg)


def fetch_usable_1v1(product: str, cfg: dict[str, Any], limit: int = 8) -> list[tuple[Path, str]]:
    from data_loader import same_product_name

    ensure_schema(cfg)
    conn = _connect(cfg, with_db=True)
    try:
        with conn.cursor() as cur:
            cur.execute(
                """
                SELECT `产品名`, `1v1文案`, `本地图片`
                FROM sogou_ads_1v1
                WHERE `可用物料`=1 AND `同名`=1 AND `本地图片`<>''
                ORDER BY crawled_at DESC
                LIMIT 200
                """
            )
            raw = cur.fetchall()
    finally:
        conn.close()
    pairs: list[tuple[Path, str]] = []
    seen: set[str] = set()
    for name, copy, local_raw in raw:
        if not same_product_name(product, str(name or "")):
            continue
        local = Path(str(local_raw or "").strip())
        text = str(copy or "").strip()
        if not local.exists() or not text:
            continue
        key = str(local.resolve())
        if key in seen:
            continue
        seen.add(key)
        pairs.append((local, text))
        if len(pairs) >= limit:
            break
    return pairs
