# -*- coding: utf-8 -*-
"""
远程 MySQL 读写 (可选 SSH 隧道)
==================================================
配置统一放在 common/db_config.py (从 db_config.example.py 复制后填写), 本模块不写任何账号密码。

    from common.mysql_client import mysql_connection, query, write_tables

    rows = query("SELECT COUNT(*) FROM ads_scenic_customer_insight_kpi_mo")
    write_tables({"ads_scenic_customer_insight_kpi_mo": df_kpi, ...})

也可以直接把某个景区 sink_data 目录下的 CSV 写入远程库:
    python3 -m common.mysql_client sink_data/PFTSCE01019153
"""

import argparse
import contextlib
import sys
from pathlib import Path

import pandas as pd
import pymysql

# 一次写入的分区键: 先删后插, 保证同一景区同一期重复跑不会产生重复数据
PARTITION_KEYS = ("scenic_id", "period_granularity")
BATCH_SIZE = 1000


def _load_config():
    try:
        from common import db_config
    except ImportError:
        raise SystemExit(
            "❌ 未找到 common/db_config.py\n"
            "   请先执行: cp common/db_config.example.py common/db_config.py 并填写连接信息"
        )
    return db_config


@contextlib.contextmanager
def mysql_connection(autocommit=False):
    """打开一个 MySQL 连接 (按配置决定是否经 SSH 隧道), 退出时自动关闭连接和隧道"""
    cfg = _load_config()
    tunnel = None
    host, port = cfg.MYSQL_HOST, cfg.MYSQL_PORT
    if getattr(cfg, "SSH_ENABLED", True):
        from sshtunnel import SSHTunnelForwarder
        tunnel = SSHTunnelForwarder(
            ssh_address_or_host=(cfg.SSH_HOST, cfg.SSH_PORT),
            ssh_username=cfg.SSH_USERNAME,
            ssh_pkey=cfg.SSH_PKEY,
            ssh_password=getattr(cfg, "SSH_PASSWORD", None),
            remote_bind_address=(cfg.MYSQL_HOST, cfg.MYSQL_PORT),
        )
        tunnel.start()
        host, port = "127.0.0.1", tunnel.local_bind_port

    conn = None
    try:
        conn = pymysql.connect(
            host=host, port=port,
            user=cfg.MYSQL_USER, password=cfg.MYSQL_PASSWORD,
            database=cfg.MYSQL_DB,
            charset=getattr(cfg, "MYSQL_CHARSET", "utf8mb4"),
            autocommit=autocommit,
        )
        yield conn
    finally:
        if conn is not None:
            conn.close()
        if tunnel is not None:
            tunnel.stop()


def query(sql, params=None, fetch="all"):
    """执行查询; fetch = 'all' | 'one'"""
    with mysql_connection(autocommit=True) as conn, conn.cursor() as cur:
        cur.execute(sql, params)
        return cur.fetchone() if fetch == "one" else cur.fetchall()


# ---------------- 写入 ----------------
def _py(v):
    """numpy 标量 -> python 原生类型, NaN -> None (pymysql 不认识 numpy 类型)"""
    if v is None:
        return None
    try:
        if pd.isna(v):
            return None
    except (TypeError, ValueError):
        pass
    return v.item() if hasattr(v, "item") else v


def _sql_type(col, series):
    if pd.api.types.is_integer_dtype(series):
        return "BIGINT"
    if pd.api.types.is_float_dtype(series):
        return "DECIMAL(20,6)"
    if col in ("address", "ext_info", "insight_interpretation", "category_detail"):
        return "VARCHAR(1024)"
    return "VARCHAR(255)"


def build_create_table_sql(table, df):
    """按 DataFrame 推断建表语句 (仅在目标表不存在且显式要求建表时使用)"""
    cols = ",\n  ".join(f"`{c}` {_sql_type(c, df[c])} NULL" for c in df.columns)
    return (
        f"CREATE TABLE IF NOT EXISTS `{table}` (\n"
        f"  `id` BIGINT NOT NULL AUTO_INCREMENT,\n"
        f"  {cols},\n"
        f"  `etl_time` DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,\n"
        f"  PRIMARY KEY (`id`),\n"
        f"  KEY `idx_scenic_period` (`scenic_id`, `period_granularity`)\n"
        f") ENGINE=InnoDB DEFAULT CHARSET=utf8mb4"
    )


def _table_columns(cur, table):
    cur.execute(
        "SELECT COLUMN_NAME FROM information_schema.COLUMNS "
        "WHERE TABLE_SCHEMA = DATABASE() AND TABLE_NAME = %s ORDER BY ORDINAL_POSITION",
        (table,),
    )
    return [r[0] for r in cur.fetchall()]


def write_tables(tables, create_if_missing=False, conn=None):
    """把 {表名: DataFrame} 写入远程库

    - 按 (scenic_id, period_granularity) 先删后插, 可重复执行
    - 只写目标表中存在的列; DataFrame 有而表里没有的列会打印警告并跳过
    - 所有表在同一个事务内完成, 任一表失败则全部回滚
    """
    if conn is None:
        with mysql_connection() as c:
            return write_tables(tables, create_if_missing, conn=c)

    summary = {}
    # 第一步: 检查/创建全部表。必须在删改数据之前完成, 因为 MySQL 的 DDL 会隐式提交事务
    with conn.cursor() as cur:
        missing_tables = [t for t in tables if not _table_columns(cur, t)]
        if missing_tables and not create_if_missing:
            raise RuntimeError(
                f"目标表不存在: {missing_tables}; 可加 --create-tables 按 CSV 结构自动建表")
        for t in missing_tables:
            cur.execute(build_create_table_sql(t, tables[t]))
            print(f"   🆕 已创建表 {t}")

    # 第二步: 所有表的 删除+写入 在同一个事务内
    try:
        with conn.cursor() as cur:
            for table, df in tables.items():
                table_cols = _table_columns(cur, table)
                missing = [c for c in df.columns if c not in table_cols]
                if missing:
                    print(f"   ⚠️  {table}: 目标表缺少列 {missing}, 这些列不写入")
                cols = [c for c in df.columns if c in table_cols]
                if not all(k in cols for k in PARTITION_KEYS):
                    raise RuntimeError(f"`{table}` 缺少分区键列 {PARTITION_KEYS}, 无法安全覆盖写入")

                parts = df[list(PARTITION_KEYS)].drop_duplicates().itertuples(index=False)
                deleted = 0
                for part in parts:
                    deleted += cur.execute(
                        f"DELETE FROM `{table}` WHERE "
                        + " AND ".join(f"`{k}` = %s" for k in PARTITION_KEYS),
                        tuple(_py(v) for v in part),
                    )

                insert_sql = (
                    f"INSERT INTO `{table}` ({', '.join(f'`{c}`' for c in cols)}) "
                    f"VALUES ({', '.join(['%s'] * len(cols))})"
                )
                rows = [tuple(_py(v) for v in r) for r in df[cols].itertuples(index=False, name=None)]
                for i in range(0, len(rows), BATCH_SIZE):
                    cur.executemany(insert_sql, rows[i:i + BATCH_SIZE])
                summary[table] = (deleted, len(rows))
                print(f"   ✅ {table}: 删除旧数据 {deleted} 行, 写入 {len(rows)} 行")
        conn.commit()
    except Exception:
        conn.rollback()
        print("❌ 写入失败, 已回滚, 远程库数据未改动")
        raise
    return summary


def read_sink_dir(sink_dir):
    """读取某景区 sink_data 目录下的 ADS 表 CSV -> {表名: DataFrame}"""
    sink_dir = Path(sink_dir)
    tables = {}
    for f in sorted(sink_dir.glob("ads_*.csv")):
        tables[f.stem] = pd.read_csv(
            f, encoding="utf-8-sig", keep_default_na=False, na_values=[""],
            dtype={"scenic_id": str, "period_granularity": str},
        )
    if not tables:
        raise SystemExit(f"❌ {sink_dir} 下没有 ads_*.csv")
    return tables


def main(argv=None):
    ap = argparse.ArgumentParser(description="把 sink_data/<景区ID> 下的 ADS 表 CSV 写入远程 MySQL")
    ap.add_argument("sink_dir", help="例: sink_data/PFTSCE01019153")
    ap.add_argument("--create-tables", action="store_true", help="目标表不存在时按 CSV 结构自动建表")
    args = ap.parse_args(argv)
    tables = read_sink_dir(args.sink_dir)
    print(f"📤 写入远程库: {len(tables)} 张表 (来自 {args.sink_dir})")
    write_tables(tables, create_if_missing=args.create_tables)


if __name__ == "__main__":
    sys.exit(main())
