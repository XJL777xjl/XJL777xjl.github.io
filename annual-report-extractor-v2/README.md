# 年报项目提取 V2

[下载完整工具包](annual_v2.zip) · [查看中文操作说明](README.txt)

工具提取在建工程本期转入固定资产金额、开发支出本期确认为无形资产金额。请先核对原表单位和项目用途，再筛选与工业智能化相关的支出。

## 2022 年测试结果

| 文件 | 范围 | 结果 |
| --- | --- | --- |
| [pilot30.xlsx](pilot30.xlsx) | 链接表前 30 家公司 | 26 家有项目明细，共 161 行，其中 72 行可换算为元 |
| [verify5.xlsx](verify5.xlsx) | [指定的 5 家公司](five.csv) | 快速和逐页模式提取的 40 行明细一致 |

30 家测试中，23 张有可比数字合计的表均与明细和相符。另有 9 张表的目标列为空或横线，4 张为空表。空白和未识别记录需回到原报表核实。以上样本用于检验程序，不代表正式研究样本。

## 运行

本目录不含原始年报和链接表。将 2022 年链接表放在脚本旁边，按[操作说明](README.txt)准备输入，在当前目录中运行以下命令。

```shell
python -m pip install pymupdf==1.26.6 openpyxl
python extract_v2.py --year 2022 --limit 30 --workers 2
python extract_v2.py --year 2022 --sample five.csv --verify --workers 2
```

[提取脚本](extract_v2.py)支持样本名单和跨年度处理。[五年累计脚本](rolling5.py)使用人工核实后的年度数据，缺失年份不会自动补零。
