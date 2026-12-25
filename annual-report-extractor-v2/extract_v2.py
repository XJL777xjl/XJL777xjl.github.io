# -*- coding: utf-8 -*-
"""年报项目提取。Python 3.10+，python -m pip install pymupdf==1.26.6 openpyxl
默认复测前30条，批量运行请显式提供 --sample 或 --all。详见 -h。
"""
import argparse
import csv
import hashlib
import json
import os
import re
import shutil
import time
import unicodedata
from concurrent.futures import ProcessPoolExecutor, as_completed
from decimal import Decimal, InvalidOperation
from pathlib import Path
from tempfile import NamedTemporaryFile
from urllib.request import Request, urlopen
import pymupdf

C, D = "在建工程", "开发支出"
MEASURE = {C:"本期转入固定资产金额", D:"确认为无形资产金额"}
UNITS = {"元":1, "千元":1000, "万元":10000, "百万元":1000000, "亿元":100000000}
UNIT = r"(百万元|亿元|万元|千元|元)"
LOCAL = re.compile(r"单位[:为]*(?:人民币)?"+UNIT)
GENERAL = re.compile(r"(?:除.{0,15}(?:说明|注明|标明|特别).{0,18}|以下金额单位.{0,15})(?:人民币|单位[:为]*)"+UNIT)
TOTAL = re.compile(r"^(?:合计|总计|合计数|总合计)[:/]*$")
FIX = re.compile(r"(?:转入|转为|转作|结转至|转增)固定资产|本期转固")
DEV = re.compile(r"(?:确认为|转为|转入|形成|结转为|转作|计入|确认的)无形资产")
MIX = re.compile(r"固定资产.{0,8}(?:无形资产|其他资产|长期资产)|无形资产.{0,6}(?:损益|固定资产)")
NUM = re.compile(r"[+-]?(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?")
EMPTY = {"", "-", "—", "--", "–", "不适用", "/", "无", "―", "——"}

def norm(v):
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC",str(v or ""))).replace("−","-")

def amount(v):
    if v in EMPTY:
        return None
    if v.startswith("(") and v.endswith(")"):
        v = "-"+v[1:-1]
    if not NUM.fullmatch(v):
        return None
    return Decimal(v.replace(",",""))

def candidate(s):
    # 允许表头中的字符分行、跨列，支持只有表头且没有章节名的页面。
    if not s or "�" in s:
        return True
    return bool(re.search(r"重要的?在建工程|开发支出(?:单位|项目|√|□)|本期转固",s)
                or (("项目" in s or "期初" in s or "年初" in s or "预算" in s) and
                    (FIX.search(s) or DEV.search(s) or "工程进度" in s or "内部开发" in s
                     or "确认为无" in s or "转入固定" in s or
                     ("工程" in s and "预算" in s and "期末" in s)
                     or ("开发支出" in s and "减少" in s and "期初" in s))))

def header(rows):
    # 仅合并表头，不让首批项目名称参与判断。
    cols = [""]*len(rows[0])
    for k,row in enumerate(rows[:8]):
        if any(re.fullmatch(r"[-+]?\d[\d,.]*%?",v) for v in row[1:]):
            break
        cols = [a+b for a,b in zip(cols,row)]
        names = [i for i,x in enumerate(cols) if re.fullmatch(
            r"(?:工程|研发|开发|在建工程|研究开发|开发支出|建设)?项目(?:名称|名)?|名称|工程名称",x)]
        if not names:
            continue
        for j,h in enumerate(cols):
            kind = C if FIX.search(h) else D if DEV.search(h) else None
            if kind and j != names[0] and any(re.search("期初|年初|预算|期末|年末|本期增加|本年增加|工程进度|内部开发",v) for v in cols):
                return (kind,names[0],j,k+1,h)
    return None

def unit_above(ctx,prev,base):
    hits = LOCAL.findall(ctx[-160:])
    if hits:
        return hits[-1],"表上方"
    if len(ctx)<90 and re.search("在建工程|开发支出",prev[-150:]):
        hits=LOCAL.findall(prev[-120:])
        if hits:
            return hits[-1],"前页表题"
    return base or ("","单位待核")

def join_tail(left,right):
    # 必须同时看到断裂的数值和可恢复的小数或千分组。禁止仅凭短项目名拼接。
    for a,b in zip(left[1:],right[1:]):
        if re.fullmatch(r"\d{1,3}",b) and a and amount(a+b) is not None:
            if a.endswith((".",",")) or ("," in a and amount(a) is None) or re.search(r"\.\d$",a):
                return True
    return False

def read_tables(page):
    found = page.find_tables(strategy="lines_strict")
    out=[]
    for t in found.tables:
        if t.col_count<3:
            continue
        rows=[[norm(x) for x in row] for row in t.extract()]
        # 有些续表右侧的装饰竖线形成额外的空窄列。
        if rows and not any(r[-1] for r in rows) and any(
              r.cells[-1] and r.cells[-1][2]-r.cells[-1][0]<9 for r in t.rows):
            rows=[r[:-1] for r in rows]
        if rows:
            out.append((t.bbox,rows))
    return sorted(out,key=lambda x:x[0][1])

def process_doc(path,mode):
    notes,errors,groups=[],[],[]
    with pymupdf.open(path) as doc:
        if not len(doc) or doc.needs_pass:
            raise ValueError("无页面或需要密码")
        texts=[norm(page.get_text("text",clip=pymupdf.INFINITE_RECT())) for page in doc]
        picked={i for i,s in enumerate(texts) if candidate(s)}
        picked.update(i+1 for i in list(picked) if i+1<len(doc) and re.search('重要的?在建工程|开发支出',texts[i][-130:]))
        if not any(texts):
            errors.append("未提取到文字，需OCR")
        base=None
        active=None
        warnings=[]
        missed=[]
        for i,s in enumerate(texts):
            p=i+1
            units=GENERAL.findall(s)
            if units:
                base=(units[-1],f"通用声明P{p}")
            pending=active if active and active["end"]==p-1 else None
            active=None
            if mode=="fast" and i not in picked and not pending:
                continue
            page=doc[i]
            try:
                tables=read_tables(page)
            except Exception as exc:
                errors.append(f"P{p} 表格解析失败 {exc}")
                continue
            recognized=False
            for idx,(box,rows) in enumerate(tables):
                n=len(rows[0])
                prev=texts[i-1] if i else ""
                ctx=norm(page.get_text("text",clip=pymupdf.Rect(0,0,page.rect.width,box[1])))
                bottom=box[3]>page.rect.height*0.78
                top=box[1]<page.rect.height*0.32
                match=header(rows)
                cont=(pending and idx==0 and top and n==pending["n"] and
                      abs(box[0]-pending["x"])<24 and abs(box[2]-pending["x2"])<24)
                if not match and not cont and bottom and i+1<len(doc) and "项目" in "".join(rows[0]) and len(rows)<=4:
                    # 表头自身跨页，如“确认为无 / 形资产”
                    try:
                        more=read_tables(doc[i+1])
                        if more and more[0][0][1]<doc[i+1].rect.height*.32 and len(more[0][1][0])==n:
                            match=header(rows+more[0][1][:2])
                    except Exception:
                        pass
                if match:
                    kind,ni,ai,start,h=match
                    if MIX.search(h):
                        notes.append(f"P{p} 混合口径未计入")
                        continue
                    if cont and pending["kind"]==kind and pending["ai"]==ai and pending["ni"]==ni:
                        g=pending
                    else:
                        unit,source=unit_above(ctx,prev,base)
                        explicit=re.search(r"\("+UNIT+r"\)",h)
                        if explicit:
                            unit,source=explicit[1],"列标题"
                        g=dict(kind=kind,ni=ni,ai=ai,n=n,start=p,end=p,unit=unit,source=source,
                               x=box[0],x2=box[2],rows=[],total=None,flags=[],skip=0,header=h)
                        groups.append(g)
                    g["skip"]=max(0,start-len(rows))
                    data=rows[start:]
                    if i not in picked and not cont:
                        missed.append(p)
                elif cont and not re.search("期初余额|本期增加|年初余额|账面价值|项目名称|期末余额","".join(rows[0])):
                    g=pending
                    data=rows[g["skip"]:]
                    g["skip"]=0
                else:
                    continue
                recognized=True
                g["end"]=p
                tail=(cont and not match and data and g["rows"] and
                      data[0][g["ni"]] and not TOTAL.fullmatch(data[0][g["ni"]]) and
                      not any(x for j,x in enumerate(data[0]) if j!=g["ni"]) and
                      any(amount(x) is not None for x in g["rows"][-1][0][1:]))
                if tail:
                    g["flags"].append(f"P{p}仅名称续行，核查拼接")
                if cont and not match and data and g["rows"] and (tail or join_tail(g["rows"][-1][0],data[0])):
                    last=g["rows"][-1]
                    last[0]=[a+b for a,b in zip(last[0],data[0])]
                    last[2]=p
                    data=data[1:]
                for row in data:
                    name=row[g["ni"]]
                    raw=row[g["ai"]]
                    if TOTAL.fullmatch(name):
                        g["total"]=raw
                        break
                    if not any(row):
                        continue
                    if not name and not raw:
                        if any(amount(a) is not None for a in row):
                            g["flags"].append(f"P{p}缺项目名")
                        continue
                    if name in ("项目名称","项目","金额","名称") and not raw:
                        continue
                    if name.startswith("小计") or name.startswith("其中"):
                        g["flags"].append(f"P{p}存在小计或其中项")
                        continue
                    g["rows"].append([row,p,p])
                if bottom and g["total"] is None:
                    active=g
                pending=None
            if not recognized and (re.search("重要的?在建工程项目本期变动|转入固定资产金额|确认为无形资产转入当期",s)
                                   or ("内部开发支出" in s and "确认为无形" in s)):
                if re.search(r"转入固定资产.{0,7}(?:无形资产|长期资产)",s):
                    notes.append(f"P{p}混合口径未计入")
                else:
                    warnings.append(p)
        for p in warnings:
            if not any(g["start"]<=p+1 and g["end"]>=p for g in groups):
                notes.append(f"P{p}疑似目标表未识别，核查口径或版式")
        if missed:
            notes.append(f"快速筛页可能漏掉P{missed}")
        return dict(pages=len(doc),picked=len(picked),groups=groups,notes=notes,errors=errors,missed=missed)


def download(url, path):
    if not re.match(r"^https?://", url, re.I):
        raise ValueError("年报链接无效")
    for attempt in range(3):
        tmp = None
        try:
            req = Request(url, headers={"User-Agent": "Mozilla/5.0"})
            with urlopen(req, timeout=60) as res, NamedTemporaryFile(
                    dir=path.parent, delete=False) as fh:
                tmp = Path(fh.name)
                shutil.copyfileobj(res, fh)
                size = res.headers.get("Content-Length")
                if size and fh.tell() != int(size):
                    raise IOError("文件未下载完整")
            with tmp.open("rb") as fh:
                if b"%PDF-" not in fh.read(1024):
                    raise ValueError("返回内容不是 PDF")
            with pymupdf.open(tmp, filetype="pdf") as doc:
                if not len(doc):
                    raise ValueError("下载文件为空")
            tmp.replace(path)
            return
        except Exception:
            if attempt == 2:
                raise
            time.sleep(2 ** attempt)
        finally:
            if tmp:
                tmp.unlink(missing_ok=True)


def process(job,root,mode,version,refresh,offline):
    code,name,year,url,duplicate,note=job
    folder=root/f"PDFs_{year}_all"
    folder.mkdir(exist_ok=True)
    cache_dir=folder/"_v2"/mode
    cache_dir.mkdir(parents=True,exist_ok=True)
    safe=re.sub(r'[\\/:*?"<>|]',"_",name)
    suffix=("_"+hashlib.sha256(url.encode()).hexdigest()[:12]) if duplicate else ""
    path=folder/f"{code}_{year}_{safe}{suffix}.pdf"
    if not path.is_file() or not path.stat().st_size:
        if offline:
            raise FileNotFoundError(f"离线模式缺少 {path.name}")
        download(url,path)
    stat=path.stat()
    key=[version,stat.st_size,stat.st_mtime_ns,code,year,mode,url]
    cache=cache_dir/(path.stem+".json")
    if not refresh and cache.exists():
        try:
            saved=json.loads(cache.read_text(encoding="utf-8"))
            if saved["key"]==key:
                return saved["result"],True
        except (OSError,ValueError,KeyError,TypeError):
            pass
    result=process_doc(path,mode)
    if mode=="verify":
        fast=process_doc(path,"fast")
        if fast["groups"]!=result["groups"]:
            result["notes"].append("两种模式明细不一致，请看逐页输出")
            result["mismatch"]=True
        result["errors"].extend("快速对照："+x for x in fast["errors"])
    if not result["errors"]:
        with NamedTemporaryFile(mode="w",encoding="utf-8",dir=cache_dir,delete=False) as f:
            json.dump(dict(key=key,result=result),f,ensure_ascii=False)
        Path(f.name).replace(cache)
    return result,False

def records(path):
    if path.suffix.lower()==".xlsx":
        from openpyxl import load_workbook
        book=load_workbook(path,read_only=True,data_only=True)
        try:
            data=list(book.worksheets[0].values)
        finally:
            book.close()
    else:
        with path.open(encoding="utf-8-sig",newline="") as fp:
            data=list(csv.reader(fp))
    if not data:
        raise ValueError(f"空文件 {path}")
    for row in data[1:]:
        if any(v is not None and str(v).strip() for v in row):
            yield dict(zip(map(norm,data[0]),row))

def stock(row):
    val=next((row[k] for k in ("公司代码","股票代码","证券代码","code") if k in row),None)
    s=re.sub(r"(?:\.0+|\.(?:SH|SZ|BJ))$","",str(val).strip(),flags=re.I)
    if not re.fullmatch("[0-9]{1,6}",s):
        raise ValueError(f"请检查代码列及其值 {val}")
    return s.zfill(6)

def jobs_for(root,year,sample,limit):
    exact=root/f"年报链接_{year}【公众号：凌小添】.xlsx"
    matches=[p for p in root.glob(f"*年报链接*{year}*.xlsx") if not p.name.startswith("~$")]
    if not exact.is_file() and len(matches)!=1:
        raise ValueError(f"{year} 年链接表缺失或不唯一")
    file=exact if exact.exists() else matches[0]
    wanted=None if sample is None else list(dict.fromkeys(stock(r) for r in sample
                      if not r.get("年份") or int(r["年份"])==year))
    groups={}
    for row in records(file):
        if row.get("年份") and int(row["年份"])!=year:
            continue
        groups.setdefault(stock(row),[]).append(row)
    order=list(groups) if wanted is None else wanted
    if limit:
        order=order[:limit]
    for code in order:
        choices=groups.get(code,[])
        if not choices:
            yield code,"",year,"",False,"链接表无此公司，核对上市日期和代码"
            continue
        def rank(r):
            url=str(r.get("年报链接") or "")
            date=re.search(r"/(\d{4}-\d\d-\d\d)/",url)
            title=norm(r.get("标题"))
            return (not bool(re.search(r"更新前|更正前|修订前|摘要|英文",title)),
                    date[1] if date else "",bool(re.search("更正|修订|更新",title)),url)
        # 未提供样本的限量试跑复用最初测试的首个链接。正式抽样/全量另选版本。
        pilot=limit and sample is None
        chosen=choices[0] if pilot else max(choices,key=rank)
        note=f"{len(choices)}份报告，优先选非旧版中发布日期较晚者，需核对版本" if len(choices)>1 else ""
        if pilot and len(choices)>1:
            note=f"试跑取首次出现版本；共{len(choices)}份，正式提取另选版本"
        if not rank(chosen)[0]:
            note+=" 仅有旧版、摘要或英文版，需核对"
        url=str(chosen.get("年报链接") or "").strip()
        yield code,str(chosen.get("公司简称") or ""),year,url,bool(len(choices)>1 and not pilot),note

def interval(a,b):
    return str(a) if a==b else f"{a}-{b}"

def audit(g):
    vals=[r[g["ai"]] for r,_,_ in g["rows"]]
    numbers=[amount(x) for x in vals]
    total=amount(g["total"]) if g["total"] else None
    subtotal=sum((x for x in numbers if x is not None),Decimal(0)) if any(x is not None for x in numbers) else None
    diff=subtotal-total if subtotal is not None and total is not None else None
    if any(x not in EMPTY and amount(x) is None for x in vals):
        state="金额格式异常"
    elif not vals and total is None:
        state="空表"
    elif subtotal is None and total is None:
        state="目标列全空或横线"
    elif total is None:
        state="无可比合计"
    elif subtotal is None:
        state="明细无数值"
    elif diff!=0:
        state="合计不符"
    else:
        state="合计相符"
    return subtotal,total,diff,state

def tables_for(jobs,results):
    details,checks,summary=[],[],[]
    for job in jobs:
        code,name,year,url,duplicate,note=job
        doc=results[(code,year)]
        idcols=[code,name,year]
        notes=[note]+doc["notes"]
        gs=doc["groups"]
        states={C:[],D:[]}
        seen=set()
        count=0
        for g in gs:
            kind=g["kind"]
            page=interval(g["start"],g["end"])
            unit=g["unit"]
            subtotal,total,diff,state=audit(g)
            flags=list(g["flags"])
            if not unit:
                flags.append("单位待核")
            if sum(gg["kind"]==kind for gg in gs)>1:
                flags.append("同类多表，核查合并与母公司范围")
            for cells,a,b in g["rows"]:
                project=cells[g["ni"]]
                raw=cells[g["ai"]]
                value=amount(raw)
                status=[]
                if value is None:
                    status.append("空白" if not raw else "占位符" if raw in EMPTY else "金额格式异常")
                if a!=b:
                    status.append("跨页拼接")
                if not project or project.startswith("其他") or len(project)<2:
                    status.append("名称待核")
                if (kind,project) in seen:
                    status.append("同名复核")
                    flags.append("项目重名")
                seen.add((kind,project))
                converted=value*UNITS[unit] if value is not None and unit else None
                details.append(idcols+[project,kind,converted,raw,unit,interval(a,b),MEASURE[kind],
                                      "；".join(status) or "有数值",state,g["source"],url])
                count+=1
            checks.append(idcols+[kind,page,g["header"],len(g["rows"]),unit,g["source"],subtotal,total,diff,state,
                                  "；".join(dict.fromkeys(flags)),url])
            states[kind].append(f"P{page} {state}")
            notes.extend(flags)
        summary.append(idcols+[count]+["；".join(states[k]) or "未识别到表" for k in (C,D)]+[
            doc.get("pages"),doc.get("picked"),",".join(map(str,doc.get("missed",[]))),
            "；".join(dict.fromkeys(x for x in notes if x)),"；".join(doc["errors"]),url])
    head=["股票代码","公司简称","年份"]
    return [("项目明细",head+["项目名称","项目类别","对应金额（元）","原表金额文本","原表单位","PDF页码","金额口径","提取状态","表内核对","单位来源","年报链接"],details),
            ("表内核对",head+["类别","PDF页码","原表表头","明细行数","原表单位","单位来源","明细数字之和（原单位）","原表合计（原单位）","差额（原单位）","核对结果","复核提示","年报链接"],checks),
            ("公司汇总",head+["明细行数","在建工程","开发支出","总页数","初筛页数","快速模式疑漏页","复核提示","错误","年报链接"],summary)]

def export(path,tables):
    from openpyxl import Workbook
    from openpyxl.cell import WriteOnlyCell
    from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
    from openpyxl.utils import get_column_letter
    book=Workbook(write_only=True)
    for title,header,records_ in tables:
        sheet=book.create_sheet(title)
        sheet.freeze_panes="D2"
        for i,h in enumerate(header,1):
            sheet.column_dimensions[get_column_letter(i)].width=38 if h in ("项目名称","复核提示","错误","在建工程","开发支出","年报链接") else max(13,len(h)*2+2,21 if "金额" in h else 0)
        sheet.append(header)
        for record in records_:
            cells=[]
            for v in record:
                c=WriteOnlyCell(sheet,value=ILLEGAL_CHARACTERS_RE.sub("",v) if isinstance(v,str) else v)
                if isinstance(v,str):
                    c.data_type="s"
                elif isinstance(v,Decimal):
                    c.number_format="#,##0.00"
                cells.append(c)
            sheet.append(cells)
        sheet.auto_filter.ref=f"A1:{get_column_letter(len(header))}{len(records_)+1}"
    tmp=path.with_suffix(".tmp.xlsx")
    book.save(tmp)
    tmp.replace(path)

def main():
    ap=argparse.ArgumentParser(description="年报项目提取V2。默认按链接表顺序试跑30个不同代码。")
    ap.add_argument("--dir",type=Path,default=Path(__file__).resolve().parent,help="链接表所在目录")
    ap.add_argument("--year",type=int,default=2022)
    ap.add_argument("--years",help="例如 2011-2022")
    ap.add_argument("--workers",type=int,default=2)
    group=ap.add_mutually_exclusive_group()
    group.add_argument("--sample",type=Path,help="固定样本 xlsx 或 UTF-8 CSV，含股票代码，可含年份")
    group.add_argument("--all",action="store_true",help="链接表全部公司")
    ap.add_argument("--limit",type=int,help="每年前N个不同代码")
    group=ap.add_mutually_exclusive_group()
    group.add_argument("--verify",action="store_true",help="逐页识别，并检查快速筛页可能遗漏的表头")
    group.add_argument("--strict",action="store_true",help="逐页识别")
    ap.add_argument("--refresh",action="store_true",help="重新解析，复用已下载PDF")
    ap.add_argument("--offline",action="store_true",help="仅使用本地PDF")
    args=ap.parse_args()
    if args.workers<1 or (args.limit is not None and args.limit<=0):
        ap.error("并行数与显式指定的limit必须为正整数")
    root=args.dir.resolve()
    sample=list(records(args.sample)) if args.sample else None
    if args.sample and not sample:
        ap.error("样本为空")
    years=[args.year]
    if args.years:
        a,b=map(int,args.years.split("-"))
        if not 1990<=a<=b<=2100:
            ap.error("年份区间无效")
        years=list(range(a,b+1))
    mode="verify" if args.verify else "strict" if args.strict else "fast"
    limit=args.limit or (None if args.all or sample is not None else 30)
    jobs=[j for y in years for j in jobs_for(root,y,sample,limit)]
    if not jobs:
        ap.error("没有匹配的公司年度")
    version=[hashlib.sha256(Path(__file__).read_bytes()).hexdigest(),pymupdf.VersionBind]
    start=time.perf_counter()
    results={}
    cached=0
    print(f"{mode} 共 {len(jobs)} 个公司年度，并行 {args.workers}",flush=True)
    with ProcessPoolExecutor(args.workers) as pool:
        futures={pool.submit(process,j,root,mode,version,args.refresh,args.offline):j for j in jobs if j[3]}
        for j in jobs:
            if not j[3]:
                results[j[0],j[2]]=dict(groups=[],notes=[],errors=["缺少链接，需核查"])
        for f in as_completed(futures):
            j=futures[f]
            try:
                result,hit=f.result()
                cached+=int(hit)
            except Exception as e:
                result=dict(groups=[],notes=[],errors=[str(e) or type(e).__name__])
            results[j[0],j[2]]=result
            print(f"[{len(results)}/{len(jobs)}] {j[0]} {j[2]} {len(result['groups'])} 张表 {' '.join(result['errors'])}",flush=True)
    out=root/"提取结果_v2"
    out.mkdir(exist_ok=True)
    tag=hashlib.sha256(str(jobs).encode()).hexdigest()[:8]
    path=out/f"项目_{years[0]}-{years[-1]}_{len(jobs)}_{mode}_{tag}.xlsx"
    tables=tables_for(jobs,results)
    export(path,tables)
    errors=sum(bool(r["errors"]) for r in results.values())
    print(path)
    print(f"耗时 {time.perf_counter()-start:.1f} 秒，缓存 {cached}，错误 {errors}，项目 {len(tables[0][2])} 条")
    if args.verify:
        print("快速筛页疑漏公司年度",sum(bool(r.get('missed') or r.get('mismatch')) for r in results.values()))
    if errors:
        raise SystemExit("请查公司汇总错误列，修复后按原命令重试。")

if __name__=="__main__":
    main()
