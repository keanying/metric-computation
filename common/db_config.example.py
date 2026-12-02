# -*- coding: utf-8 -*-
"""
远程 MySQL 连接配置 (模板)
==================================================
使用方式:
    cp common/db_config.example.py common/db_config.py
    然后在 common/db_config.py 中填写真实的 host / 账号 / 密码 / 密钥路径。

common/db_config.py 已加入 .gitignore, 不会被提交; 请勿把真实密码写进本模板文件。
"""

# ---------- SSH 跳板 (堡垒机) ----------
SSH_ENABLED = True                      # 在内网可直连 MySQL 时可设为 False, 跳过 SSH 隧道
SSH_HOST = "<ssh_host>"                 # 例: 10.x.x.x
SSH_PORT = 22                           # SSH 端口
SSH_USERNAME = "<ssh_username>"
SSH_PKEY = "/path/to/mysql_connector.pem"   # pem 私钥路径
SSH_PASSWORD = None                     # 使用 pem 时保持 None

# ---------- MySQL ----------
MYSQL_HOST = "<mysql_host>"             # 远程 RDS 地址 (走隧道时为隧道的 remote_bind_address)
MYSQL_PORT = 3306
MYSQL_USER = "<mysql_user>"
MYSQL_PASSWORD = "<mysql_password>"
MYSQL_DB = "<mysql_db>"
MYSQL_CHARSET = "utf8mb4"
