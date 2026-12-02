# metric_computation
metric_computation
源文件目录:src_data 后续按照给的ID创建
输出文件目录:sink_data 后续按照给的ID创建
历史参考逻辑目录:previous_logic
新逻辑目录:logic 后续按照给的ID创建

## 运行

```bash
pip install -r requirements.txt
python3 logic/<景区ID>/process_data_compare.py              # 产出 CSV 到 sink_data/<景区ID>/
python3 logic/<景区ID>/process_data_compare.py --to-mysql   # 同时写入远程 MySQL
python3 -m common.mysql_client sink_data/<景区ID>           # 把已有 CSV 单独写入远程 MySQL
```

## 远程 MySQL 配置

`cp common/db_config.example.py common/db_config.py`，在 `common/db_config.py` 中填写 SSH 跳板、MySQL host/账号/密码、pem 路径。
该文件已加入 `.gitignore`，不会被提交。

写入规则：按 `(scenic_id, period_granularity)` 先删后插（可重复执行），10 张表在同一事务内，失败整体回滚；
远程表不存在时报错，加 `--create-tables` 可按 CSV 结构自动建表。
