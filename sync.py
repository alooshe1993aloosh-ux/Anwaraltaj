import csv,io,json,os,re,urllib.request,urllib.parse
URL="https://script.google.com/macros/s/AKfycbySfEIJ3YkQ54DyqGe1A7US5FUiiRHkbY114Mxdwpcv6ngkxEIzN3te2YGI185x9s-V/exec"
def load():
    body=json.dumps({"t":"sync","key":os.environ["SYNC_KEY"].strip()}).encode()
    req=urllib.request.Request(URL,data=body,headers={"Content-Type":"text/plain;charset=utf-8"})
    raw=urllib.request.urlopen(req,timeout=120).read().decode("utf-8")
    try: d=json.loads(raw)
    except ValueError: raise SystemExit("السكربت ما رجّع بيانات، تأكد من المفتاح والنشر: "+raw[:40])
    if not d.get("ok") or len(d["tabs"].get("",[]))<2: raise SystemExit("بيانات المواد ناقصة، ما عدّلت items.json")
    return d["tabs"]
TABS=load()
def get(sheet=None):
    return TABS[sheet or ""]
def n(v):
    try:return int(float(v))
    except:return 0
PAT=re.compile(r"\s*ل+\s*ا+\s*يوجد.*$")
AR=str.maketrans("٠١٢٣٤٥٦٧٨٩٫٬","0123456789.,")
def pf(v):
    try:return float(str(v).translate(AR).replace(",","").strip())
    except:return 0
def prices_tab(col):
    """تبويب 'أسعار': الرمز -> السعر. يرجع None إذا التبويب غير موجود أو فاضي."""
    try: t=get("أسعار")
    except Exception as e:
        print("tab أسعار: غير متاح ->",e);return None
    if len(t)<2: return None
    h=[c.strip() for c in t[0]]
    try: ci=h.index("الرمز")
    except ValueError: ci=0
    pi=h.index(col) if col in h else (h.index("السعر") if "السعر" in h else 1)
    print("عمود السعر المستخدم:",h[pi] if pi<len(h) else pi)
    P={};dup=0
    for r in t[1:]:
        if len(r)<=max(ci,pi): continue
        c=r[ci].strip();p=pf(r[pi])
        if not c or p<=0: continue
        if c in P and P[c]!=p: dup+=1
        P[c]=p
    print("أسعار مقروءة:",len(P),"| رموز مكررة بسعرين مختلفين:",dup)
    return P or None
rows=get()[1:]
st={}
try:
    for k in get("إعدادات"):
        if len(k)>1 and k[0].strip(): st[k[0].strip()]=k[1].strip()
except Exception as e: print("settings:",e)
items=[]
for x in rows:
    x=(x+[""]*13)[:13]
    if not x[0].strip() or not x[1].strip(): continue
    if x[10].strip() in ("لا","no","No","0","مخفي"): continue
    items.append({"code":x[0].strip(),"name":x[1].strip(),"u1":PAT.sub("",x[2]).strip(),"u2":x[3].strip(),"c2":n(x[4]),"u3":x[5].strip(),"c3":n(x[6]),"cat":x[7].strip(),"sale":x[8].strip(),"price":pf(x[9])})
    if x[12].strip()=="نعم": items[-1]["new"]=1
P=prices_tab(st.get("عمود السعر","السعر"))
if P is None and any(it["price"] for it in items):
    print("تبويب أسعار فاضي/غير موجود: استعملت أسعار عمود J من شيت المواد:",sum(1 for i in items if i["price"]),"من",len(items))
elif P is None:
    # حماية: التبويب مفقود/فاضي -> نحافظ على آخر أسعار معروفة، وإلا عمود J
    old={}
    try:
        for o in json.load(open("items.json",encoding="utf-8"))["items"]:
            if o.get("price"): old[o["code"]]=o["price"]
    except Exception: pass
    if old:
        for it in items:
            if it["code"] in old: it["price"]=old[it["code"]]
        print("لم أجد أسعار جديدة: حافظت على آخر أسعار معروفة:",len(old))
    else:
        print("لم أجد تبويب أسعار: استعملت عمود J")
else:
    codes={it["code"] for it in items}
    allcodes={r[0].strip() for r in rows if r and r[0].strip()}
    z={}
    for c in allcodes: z.setdefault(c.lstrip("0"),[]).append(c)
    hit=fuzzy=0;missing=[]
    for it in items: it["price"]=0
    for c,p in P.items():
        # مطابقة تامة أولاً، ثم بدون أصفار فقط إذا كانت غير ملتبسة
        t=c if c in allcodes else (z[c.lstrip("0")][0] if len(z.get(c.lstrip("0"),[]))==1 else None)
        if t is None: missing.append(c);continue
        if t!=c: fuzzy+=1
        P[c]=(t,p)
    byc={it["code"]:it for it in items}
    for c,v in P.items():
        if isinstance(v,tuple):
            t,p=v
            if t in byc: byc[t]["price"]=p;hit+=1
    print(f"مواد ظاهرة بسعر: {sum(1 for i in items if i['price'])} من {len(items)}")
    print(f"أسعار طُبّقت: {hit} | مطابقة بدون أصفار: {fuzzy} | رموز بالتصدير بلا مادة: {len(missing)}",missing[:15])
# الأكثر مبيعا: تبويب يكتبه لوحة التحكم (الرمز، عدد الطلبات)
try:
    bt=get("الأكثر مبيعا")
    if bt and len(bt[0])>1 and bt[0][0].strip()=="الرمز" and bt[0][1].strip()=="عدد الطلبات":
        rk={}
        for r in bt[1:]:
            c=r[0].strip() if r else ""
            if c and c not in rk: rk[c]=len(rk)+1
        for it in items:
            if it["code"] in rk: it["best"]=rk[it["code"]]
        print("الأكثر مبيعا:",sum(1 for i in items if i.get("best")))
    else: print("تبويب الأكثر مبيعا غير موجود بعد")
except Exception as e: print("best:",e)
print("جديد:",sum(1 for i in items if i.get("new")))
# المعرّفات: تبويب "معرّفات" تكتبه لوحة التحكم (الرمز، المعرّف)
G={}
try:
    gt=get("معرّفات")
    for r in gt[1:]:
        if len(r)>1 and re.fullmatch(r"[0-9a-fA-F-]{36}",r[1].strip()) and r[0].strip(): G[r[0].strip()]=r[1].strip().lower()
    print("معرّفات من التبويب:",len(G))
except Exception as e: print("guids:",e)
json.dump({"items":items,"settings":st,"guids":G},open("items.json","w",encoding="utf-8"),ensure_ascii=False,separators=(",",":"))
print(len(items))
