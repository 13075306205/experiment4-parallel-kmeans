> 网页端上传时，完整项目（含 `code/`、`data/`、`figures/`、`results/` 和 `hadoop-conf/`）已打包为 `experiment4-parallel-kmeans.zip`。下载并解压后，即可按下面的目录结构查看和运行。

# 实验四：并行化数据挖掘算法设计

本项目使用 Hadoop Streaming 实现并行 K-Means 聚类，并提供纯 Python 单机版作为对照。两种实现采用相同的初始中心、距离公式和停止条件。

## 运行方法

```bash
python3 code/generate_data.py
python3 code/baseline_kmeans.py
python3 code/run_parallel.py
python3 code/compare_results.py
python3 code/plot_results.py
```

## 文件说明

- `code/baseline_kmeans.py`：单机版 K-Means
- `code/mapper_update.py`、`code/reducer_update.py`：并行版每轮中心更新
- `code/mapper_assign.py`：使用最终中心生成标签
- `code/run_parallel.py`：Hadoop Streaming 驱动脚本
- `code/compare_results.py`：结果一致性检查
- `results/`：运行结果
- `figures/`：实验报告图片
