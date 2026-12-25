"""对人工复核的两类智能化年度金额做连续五年滚动求和。支持 .xlsx 或 UTF-8 CSV。"""
import argparse
import csv
from decimal import Decimal
from pathlib import Path
from extract_v2 import amount, norm, stock, records

FIELDS=["股票代码","年份","智能化转固元","智能化开发转无形元","已核实","复核依据"]

def rolling(data):
    db={}
    for r in data:
        c=stock(r)
        y=int(r["年份"])
        if (c,y) in db:
            raise ValueError(f"{c} {y} 公司年度重复，请核对")
        a,b=(amount(norm(str(r[k]))) if r.get(k) is not None else None for k in FIELDS[2:4])
        if str(r.get("已核实","")).strip()=="是":
            if a is None or b is None:
                raise ValueError(f"{c} {y} 已核实但金额缺失或格式不正确")
            db[c,y]=(a,b)
        else:
            db[c,y]=None
    for c,y in sorted(db):
        if not 2015<=y<=2022:
            continue
        span=range(y-4,y+1)
        missing=[t for t in span if db.get((c,t)) is None]
        if missing:
            yield [c,y,None,None,None,",".join(map(str,missing))]
        else:
            a,b=[sum((db[c,t][j] for t in span),Decimal(0)) for j in (0,1)]
            yield [c,y,a,b,a+b,""]

def run():
    ap=argparse.ArgumentParser(description=__doc__)
    ap.add_argument("file",type=Path,help="复核后的年度金额表，或配合 --template 传入提取结果")
    ap.add_argument("--template",action="store_true",help="读取公司汇总，生成空白年度复核模板")
    args=ap.parse_args()
    if args.template:
        from openpyxl import load_workbook
        book=load_workbook(args.file,read_only=True,data_only=True)
        try:
            rows=[[r[0],r[2],None,None,None,None] for r in book["公司汇总"].iter_rows(min_row=2,values_only=True)]
        finally:
            book.close()
        fields=FIELDS
        suffix="_年度待复核.csv"
    else:
        rows=list(rolling(records(args.file)))
        fields=["股票代码","年份","五年智能化转固元","五年智能化开发转无形元","五年累计元","缺失或未核实年份"]
        suffix="_五年累计.csv"
    out=args.file.with_name(args.file.stem+suffix)
    if out.exists():
        raise FileExistsError(f"文件已存在，请先另存原文件以保护复核结果 {out}")
    with out.open("x",encoding="utf-8-sig",newline="") as f:
        writer=csv.writer(f)
        writer.writerow(fields)
        writer.writerows(rows)
    print(out)

if __name__=="__main__":
    run()
