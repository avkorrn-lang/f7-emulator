#!/usr/bin/env python3
"""Read-only numeric/formula acceptance of Excel reports from independent expected-source expressions."""
import argparse, hashlib, json, math, sys, re
from pathlib import Path
from collections import Counter
from numbers import Real
import openpyxl
from openpyxl.utils.cell import coordinate_from_string, column_index_from_string
from openpyxl.utils import get_column_letter

def number(x):
    return isinstance(x,Real) and not isinstance(x,bool) and math.isfinite(x)
def read_number(x):
    if not number(x): raise ValueError("absent or nonnumeric source/expected value")
    return x
def coord(x):
    c,r=coordinate_from_string(x.upper())
    if not 1<=r<=1048576 or not 1<=column_index_from_string(c)<=16384:
        raise ValueError("invalid Excel coordinate")
    return c+str(r)
def sha(p):
    h=hashlib.sha256()
    with p.open("rb") as f:
        for chunk in iter(lambda:f.read(1024*1024),b""):h.update(chunk)
    return h.hexdigest()
class Book:
    def __init__(self,p):
        self.p=p
        if p.suffix.lower()==".xls":
            import xlrd
            self.w=xlrd.open_workbook(str(p),on_demand=True);self.old=True
        else:
            if p.suffix.lower()!=".xlsx": raise ValueError("only XLS/XLSX supported")
            self.w=openpyxl.load_workbook(p,read_only=False,data_only=True,keep_links=False);self.old=False
    def get(self,s,c):
        if self.old:
            col,row=coordinate_from_string(c)
            return self.w.sheet_by_name(s).cell_value(row-1,column_index_from_string(col)-1)
        return self.w[s][c].value
    def close(self):
        if self.old:self.w.release_resources()
        else:self.w.close()

def expr(x,sources,depth=0):
    if depth>50:raise ValueError("expression nested too deeply")
    if number(x):return x
    if not isinstance(x,dict):raise ValueError("invalid expected expression")
    if set(x)=={"source","sheet","cell"}:
        return read_number(sources[x["source"]].get(x["sheet"],coord(x["cell"])))
    ops=set(x)-{"zero"}
    if len(ops)!=1:raise ValueError("one operation required")
    op=next(iter(ops));v=x[op]
    if not isinstance(v,list):raise ValueError("operation needs list")
    if "zero" in x and op not in ("div","percent"):raise ValueError("zero rule applies only to division")
    ev=lambda z:expr(z,sources,depth+1)
    if op in ("sum","add") and v:return read_number(sum(ev(z) for z in v))
    if len(v)!=2:raise ValueError("invalid arity")
    l=ev(v[0])
    if op=="round":
        if type(v[1]) is not int or not -12<=v[1]<=12:raise ValueError("invalid rounding precision")
        return read_number(round(l,v[1]))
    r=ev(v[1])
    if op=="sub":return read_number(l-r)
    if op=="mul":return read_number(l*r)
    if op in ("div","percent"):
        if r==0:
            if "zero" not in x:raise ZeroDivisionError("undefined denominator, no approved zero rule")
            return read_number(x["zero"])
        return read_number(l/r*(100 if op=="percent" else 1))
    raise ValueError("unsupported operator")
def main(manifest,out):
    m=json.loads(manifest.read_text(encoding="utf-8"));base=manifest.parent
    path=lambda p:(base/p).resolve()
    protected={manifest}
    protected.update(path(v) for v in m["sources"].values())
    for q in m["reports"]:
        protected.add(path(q["file"]));protected.add(path(q.get("recalculated",q["file"])))
    if out in protected:raise ValueError("output path collides with source, manifest or report")
    sources={};result={"sources":{},"reports":[],"totals":{}}
    total=Counter()
    try:
        for k,v in m["sources"].items():
            p=path(v);sources[k]=Book(p);result["sources"][k]={"name":p.name,"sha256":sha(p)}
        seen_files=set()
        for q in m["reports"]:
            p=path(q["file"])
            if p in seen_files:raise ValueError("duplicate report path")
            seen_files.add(p)
            if p.suffix.lower()!=".xlsx":raise ValueError("reports must be XLSX")
            w=openpyxl.load_workbook(p,data_only=False,keep_links=False)
            recalc_path=path(q.get("recalculated",q["file"]))
            data=Book(recalc_path)
            recalc_formula=openpyxl.load_workbook(recalc_path,data_only=False,keep_links=False) if recalc_path!=p else w
            counts=Counter()
            per={s:Counter() for s in w.sheetnames}
            issues=[];excluded=[];seen=set()
            def bump(s,k):
                counts[k]+=1
                per.setdefault(s,Counter())[k]+=1
            def issue(s,c,k,**kw):
                bump(s,k);issues.append({"sheet":s,"cell":c,"kind":k,**kw})
            def key(e):
                s=e["sheet"];c=coord(e["cell"])
                if (s,c) in seen:raise ValueError(f"duplicate expectation/exclusion {s}!{c}")
                seen.add((s,c));return s,c
            try:
                if data.old or data.w.sheetnames!=w.sheetnames:raise ValueError("recalculated copy sheets differ")
                for e in q.get("exclude",[]):
                    s,c=key(e)
                    if not e.get("reason","").strip():raise ValueError("exclusion reason required")
                    if s not in w or not(number(w[s][c].value) or w[s][c].data_type=="f"):
                        issue(s,c,"invalid_exclusion",reason=e["reason"]);continue
                    bump(s,"excluded");excluded.append({"sheet":s,"cell":c,"reason":e["reason"]})
                for e in q["cells"]:
                    s,c=key(e);bump(s,"planned")
                    if s not in w:
                        issue(s,c,"missing",reason="sheet absent");continue
                    raw=w[s][c];v=data.get(s,c)
                    if raw.data_type!="f" and number(raw.value) and (not number(v) or raw.value!=v):
                        issue(s,c,"invalid_copy",reason="numeric constant differs in recalculated copy");continue
                    if raw.data_type=="f":
                        bump(s,"formula_values")
                        if recalc_formula[s][c].value!=raw.value:
                            issue(s,c,"invalid_copy",reason="formula differs between original and recalculated copy");continue
                        if "formula" in e:
                            f=e["formula"];f=[f] if isinstance(f,str) else f
                            bump(s,"formula_contracts")
                            if raw.value not in f:issue(s,c,"formula_mismatch",actual=raw.value,expected=f)
                        else:bump(s,"formula_contract_unavailable")
                    elif "formula" in e:
                        bump(s,"formula_contracts");issue(s,c,"formula_mismatch",actual=raw.value,expected=e["formula"])
                    try:expected=expr(e["expected"],sources)
                    except Exception as er:
                        issue(s,c,"unverified",reason=f"expected calculation unavailable: {er}");continue
                    if not number(raw.value) and raw.data_type!="f":
                        issue(s,c,"missing",actual=raw.value,expected=expected,reason="expected numeric or formula cell");continue
                    if not number(v):
                        issue(s,c,"unverified",actual=v,expected=expected,reason="no numeric cached result; recalculate in isolated copy");continue
                    ab=e.get("abs_tol",1e-8);rel=e.get("rel_tol",1e-10)
                    if not number(ab) or not number(rel) or ab<0 or rel<0:raise ValueError("illegal tolerance")
                    bump(s,"checked")
                    if math.isclose(v,expected,abs_tol=ab,rel_tol=rel):bump(s,"matched")
                    else:issue(s,c,"value_mismatch",actual=v,expected=expected,reason=e.get("reason",""))
                for sh in w:
                    for row in sh:
                        for c in row:
                            if number(c.value) or c.data_type in ("f","e"):
                                bump(sh.title,"numeric_formula_or_error")
                                if (sh.title,c.coordinate) not in seen:
                                    issue(sh.title,c.coordinate,"unlisted",actual=c.value)
                fail=sum(counts[k] for k in ("invalid_exclusion","invalid_copy","missing","unverified","formula_mismatch","value_mismatch","unlisted"))
                rr={"name":p.name,"sha256":sha(p),"recalculated_sha256":sha(data.p),"status":"pass" if not fail else "fail","counts":dict(counts),"by_sheet":{s:dict(z) for s,z in per.items()},"issues":issues,"excluded":excluded}
                result["reports"].append(rr);total.update(counts)
            finally:
                if recalc_formula is not w:recalc_formula.close()
                w.close();data.close()
        if not result["reports"]:raise ValueError("no reports")
    finally:
        for b in sources.values():b.close()
    result["totals"]=dict(total)
    result["status"]="pass" if all(x["status"]=="pass" for x in result["reports"]) else "fail"
    out.write_text(json.dumps(result,ensure_ascii=False,indent=2),encoding="utf-8")
    print(json.dumps({"status":result["status"],"counts":result["totals"]},ensure_ascii=False))
    return 0 if result["status"]=="pass" else 1
if __name__=="__main__":
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("manifest",type=Path);parser.add_argument("--output",type=Path,required=True)
    a=parser.parse_args()
    try:sys.exit(main(a.manifest.resolve(),a.output.resolve()))
    except (OSError,ValueError,TypeError,KeyError,ImportError) as e:
        print(f"Audit could not complete: {e}",file=sys.stderr);sys.exit(2)
