# -*- coding: utf-8 -*-
"""
تصحیح خودکار پاسخ‌برگ - طرح سنجش پیشرفت تحصیلی
اجرا:   python tashih.py  "پاسخبرگ 701.pdf"   (پایه از روی کد کلاس در اسم فایل تشخیص داده می‌شود)
پیش‌نیاز (یک بار):  pip install pymupdf opencv-python openpyxl numpy pillow
کلیدها، درس‌ها، نمره‌ی منفی و بقیه‌ی تنظیمات از «کارنامه.xlsx» خوانده می‌شوند.
"""
import sys, os, re
import numpy as np, cv2, openpyxl
try: import pymupdf as fitz
except ImportError: import fitz
from openpyxl.styles import PatternFill, Font, Alignment
import karname

NQ = karname.NQ
DPI = 150
# مرز «پر بودن»: اگر در تنظیمات «خودکار» باشد، برای هر برگه جدا حساب می‌شود
# (مداد کم‌رنگ هم دیده شود) ولی هیچ‌وقت از این بازه بیرون نمی‌رود.
THR_MIN, THR_MAX = 110, 140
FAINT_BAND = 15          # خانه‌ای که تیرگی‌اش این‌قدر نزدیک مرز باشد «کم‌رنگ» علامت می‌خورد

def kmeans1d(v,k):
    v=np.float32(v).reshape(-1,1)
    _,lab,c=cv2.kmeans(v,k,None,(cv2.TERM_CRITERIA_EPS+cv2.TERM_CRITERIA_MAX_ITER,100,0.1),10,cv2.KMEANS_PP_CENTERS)
    return np.sort(c.ravel())

def read_sheet(g,s=None):
    """g: grayscale crop containing only the answer grid.
    returns (res, info): res = 30 lists of 4 darkness values (q1..30, options الف..د);
    info = positions of every bubble and whether all 10 rows were really found."""
    H,W=g.shape
    if s is None: s=W/530.0
    th=cv2.adaptiveThreshold(g,255,cv2.ADAPTIVE_THRESH_MEAN_C,cv2.THRESH_BINARY_INV,int(21*s)|1,10)
    cs,_=cv2.findContours(th,cv2.RETR_LIST,cv2.CHAIN_APPROX_SIMPLE)
    pts=[]
    for c in cs:
        x,y,w,h=cv2.boundingRect(c)
        if 17*s<=w<=36*s and 8*s<=h<=21*s and 1.3<w/h<3.2: pts.append((x+w/2,y+h/2,w,h))
    pts=np.array(pts)
    for _ in range(4):
        xs=kmeans1d(pts[:,0],12)
        d=np.abs(pts[:,0][:,None]-xs[None,:]); lab=d.argmin(1)
        cnt=np.bincount(lab,minlength=12)
        bad=[k for k in range(12) if cnt[k]<6]
        if not bad: break
        pts=pts[~np.isin(lab,bad)]
    near=pts[np.min(np.abs(pts[:,0][:,None]-xs[None,:]),axis=1)<6*s]
    yv=np.sort(near[:,1]); groups=[[yv[0]]]
    for y in yv[1:]:
        (groups[-1].append(y) if y-groups[-1][-1]<5*s else groups.append([y]))
    groups=[g_ for g_ in groups if len(g_)>=6]
    gy=np.array([np.median(g_) for g_ in groups])
    rows_ok = len(gy)==10
    if not rows_ok:
        # ردیف‌ها کامل پیدا نشد؛ جایشان حدس زده می‌شود و برگه برای بازبینی علامت می‌خورد
        d=np.median(np.diff(gy)); gy=gy[0]+d*np.arange(10)
    ys=gy
    bw=int(np.median(pts[:,2])*0.35); bh=int(np.median(pts[:,3])*0.3)
    dark=lambda x,y:255-g[int(y-bh):int(y+bh),int(x-bw):int(x+bw)].mean()
    res={}; pos={}
    # blocks right-to-left: cols 8-11 => q1-10, 4-7 => 11-20, 0-3 => 21-30 ; inside block right-most = الف
    for b,qs in ((2,0),(1,10),(0,20)):
        cols=xs[b*4:b*4+4][::-1]
        for r,y in enumerate(ys):
            res[qs+r+1]=[dark(x,y) for x in cols]
            pos[qs+r+1]=[(int(x),int(y)) for x in cols]
    return res, {"pos":pos,"rows_ok":rows_ok,"bw":bw,"bh":bh}

def page_threshold(r, manual=None):
    """مرز «پر بودن» برای این برگه. manual: عدد از تنظیمات، یا None یعنی خودکار."""
    if manual: return float(manual)
    v=np.clip(np.array([r[q] for q in range(1,NQ+1)]).ravel(),0,255).astype(np.uint8).reshape(-1,1)
    otsu,_=cv2.threshold(v,0,255,cv2.THRESH_BINARY+cv2.THRESH_OTSU)
    return float(min(THR_MAX,max(THR_MIN,otsu)))

def decide(vals,thr):
    """(پاسخ، کم‌رنگ؟)  پاسخ: ۰ نزده، ۱ تا ۴ گزینه، ‎-1 دوگزینه‌ای"""
    o=sorted(range(4),key=lambda i:-vals[i]); a,b=vals[o[0]],vals[o[1]]
    # کم‌رنگ: خانه‌ی اصلی نزدیک مرز است، یا خانه‌ی دوم هم تقریباً به اندازه‌ی آن تیره است (پاک‌شده یا نیمه‌پر)
    faint = abs(a-thr)<FAINT_BAND or (a>=thr and b>=thr-FAINT_BAND and b>0.5*a)
    if a<thr: return 0,faint
    if b>=thr and b>0.75*a: return -1,faint
    return o[0]+1,faint

def bubble_pts(g,s):
    th=cv2.adaptiveThreshold(g,255,cv2.ADAPTIVE_THRESH_MEAN_C,cv2.THRESH_BINARY_INV,int(21*s)|1,10)
    cs,_=cv2.findContours(th,cv2.RETR_LIST,cv2.CHAIN_APPROX_SIMPLE)
    p=[]
    for c in cs:
        x,y,w,h=cv2.boundingRect(c)
        if 17*s<=w<=36*s and 8*s<=h<=21*s and 1.3<w/h<3.2: p.append((x+w/2,y+h/2))
    return np.array(p)

def locate(im):
    """پیدا کردن خودکار جدول پاسخ‌برگ در نیمه‌ی چپ صفحه"""
    H,W=im.shape; reg=im[:, :int(W*0.55)]
    s=(W*0.48)/530.0
    p=bubble_pts(reg,s)
    if len(p)<60: return 0,None
    ys=np.sort(p[:,1]); groups=[[ys[0]]]
    for y in ys[1:]:
        (groups[-1].append(y) if y-groups[-1][-1]<5*s else groups.append([y]))
    rows=[np.median(g) for g in groups if len(g)>=9]
    if len(rows)<6: return 0,None
    # طولانی‌ترین رشته‌ی ردیف‌های با فاصله‌ی منظم
    rows=np.array(rows); best=(0,0)
    for i in range(len(rows)):
        j=i
        while j+1<len(rows) and rows[j+1]-rows[j]<40*s: j+=1
        if j-i>best[1]-best[0]: best=(i,j)
    y0,y1=rows[best[0]],rows[best[1]]
    sel=p[(p[:,1]>y0-8*s)&(p[:,1]<y1+8*s)]
    x0,x1=sel[:,0].min(),sel[:,0].max()
    m=int(30*s)
    crop=reg[max(0,int(y0-m)):int(y1+m), max(0,int(x0-m)):int(x1+m)]
    return best[1]-best[0]+1, (crop,s)

def best_crop(img):
    best=(0,None)
    for r in (None,cv2.ROTATE_180,cv2.ROTATE_90_CLOCKWISE,cv2.ROTATE_90_COUNTERCLOCKWISE):
        im=img if r is None else cv2.rotate(img,r)
        if im.shape[0]>im.shape[1]: continue
        n,c=locate(im)
        if n>best[0]: best=(n,c)
    return best[1]

def class_and_grade(pdf):
    """کد کلاس (سه رقم اول اسم فایل) و پایه (رقم اول کد کلاس)"""
    bn=os.path.basename(pdf).translate(str.maketrans("۰۱۲۳۴۵۶۷۸۹","0123456789"))
    m=re.search(r"\d{3}",bn)
    cls=m.group(0) if m else os.path.splitext(bn)[0]
    grade=int(cls[0]) if m else None
    return cls,grade

OPT=["-"]+karname.OPTS

def main(pdf, S=None):
    if S is None: S=karname.load_settings(os.path.dirname(os.path.abspath(pdf)))
    cls,grade=class_and_grade(pdf)
    if len(sys.argv)>2 and sys.argv[2].isdigit(): grade=int(sys.argv[2])
    if grade is None:
        print("پایه مشخص نیست. اسم فایل باید کد کلاس داشته باشد (مثل «پاسخبرگ 701.pdf») یا اجرا: python tashih.py file.pdf 7"); return
    if grade not in S["keys"]:
        print(f"برای پایه‌ی {grade} کلیدی در شیت «{karname.KEYS_SHEET}» نیست؛ این فایل تصحیح نشد."); return
    KEY=S["keys"][grade]; subs=S["subs"]
    nokey=[q+1 for q,k in enumerate(KEY) if not k]
    print("پایه", grade, ("— سؤال‌های بی‌کلید (حساب نمی‌شوند): "+"، ".join(map(str,nokey))) if nokey else "")
    RECORDS=[]
    names=[]
    nf=os.path.splitext(pdf)[0]+".txt"
    if os.path.exists(nf):
        names=[l.strip() for l in open(nf,encoding="utf-8") if l.strip()]
    chk=os.path.join(os.path.dirname(os.path.abspath(pdf)),"check_"+os.path.splitext(os.path.basename(pdf))[0]); os.makedirs(chk,exist_ok=True)
    doc=fitz.open(pdf)
    wb=openpyxl.Workbook(); ws=wb.active; ws.title="نتایج"; ws.sheet_view.rightToLeft=True
    head=["ردیف","صفحه","نام"]
    for n,_,_ in subs: head+=[n+" درست",n+" غلط",n+" نزده",n+" درصد"]
    head+=["جمع درست","درصد کل","هشدار"]+[f"س{q}" for q in range(1,NQ+1)]
    ws.append(head)
    yel=PatternFill("solid",fgColor="FFF2A8"); red=PatternFill("solid",fgColor="F8C9C9"); grn=PatternFill("solid",fgColor="D5F0D5")
    for i,page in enumerate(doc):
        pix=page.get_pixmap(dpi=DPI,colorspace=fitz.csGRAY)
        img=np.frombuffer(pix.samples,np.uint8).reshape(pix.height,pix.stride)[:,:pix.width*pix.n]
        if pix.n>1: img=img.reshape(pix.height,pix.width,pix.n)[:,:,0]
        img=np.ascontiguousarray(img)
        gc=best_crop(img)
        g=gc[0] if gc else img
        try:
            if gc is None: raise ValueError("جدول پاسخ‌برگ پیدا نشد")
            r,info=read_sheet(*gc)
        except Exception as e:
            cv2.imencode(".jpg",img)[1].tofile(os.path.join(chk,f"page_{i+1:03d}_FULL.jpg"))
            cv2.imencode(".jpg",g)[1].tofile(os.path.join(chk,f"page_{i+1:03d}_CROP.jpg"))
            RECORDS.append({"page":i+1,"ans":None,"warn":"برگه خوانده نشد"})
            ws.append([i+1,i+1,names[i] if i<len(names) else "","خطا در خواندن: "+str(e)])
            print(f"صفحه {i+1}: خوانده نشد ({e})"); continue
        thr=page_threshold(r,S.get("thr"))
        dec=[decide(r[q],thr) for q in range(1,NQ+1)]
        ans=[v for v,_ in dec]
        warn=[]
        if not info["rows_ok"]: warn.append("ردیف‌ها کامل پیدا نشد — کل برگه بازبینی شود")
        warn+=[f"س{q+1} دوگزینه" for q,v in enumerate(ans) if v==-1]
        faint=[q+1 for q,(v,fz) in enumerate(dec) if fz]
        if faint: warn.append("کم‌رنگ (بازبینی): "+"، ".join(f"س{q}" for q in faint))
        sc,(tc,tw,te,tp)=karname.score(ans,KEY,subs,S["neg"],S["double_wrong"])
        row=[i+1,i+1,names[i] if i<len(names) else ""]
        for x in sc: row+=x
        row+=[tc,tp," / ".join(warn)]
        row+=[("؟" if v==-1 else OPT[v]) for v in ans]
        # گزینه‌هایی که در کارنامه هاشور می‌خورند: فقط پاسخ پذیرفته‌شده، و برای دوگزینه‌ای همه‌ی خانه‌های پر
        marks=[([o+1 for o in range(4) if r[q][o]>=thr] if ans[q-1]==-1 else ([ans[q-1]] if ans[q-1]>0 else []))
               for q in range(1,NQ+1)]
        RECORDS.append({"page":i+1,"ans":ans,"marks":marks,"warn":" / ".join(warn)})
        ws.append(row); R=ws.max_row
        for q in range(NQ):
            cell=ws.cell(R,len(head)-NQ+1+q); v=ans[q]
            cell.fill = yel if (v==-1 or q+1 in faint) else (grn if KEY[q] and v==KEY[q] else (red if v>0 else PatternFill()))
        # تصویر کنترلی: سبز = خوانده‌شده، زرد = دوگزینه‌ای، قرمز = کم‌رنگ (با چشم بررسی شود)
        vis=cv2.cvtColor(g,cv2.COLOR_GRAY2BGR); bw,bh=info["bw"]+3,info["bh"]+3
        for q in range(1,NQ+1):
            for o,(x,y) in enumerate(info["pos"][q]):
                if o+1 in marks[q-1]:
                    col=(0,200,255) if ans[q-1]==-1 else (0,170,0)
                    cv2.rectangle(vis,(x-bw,y-bh),(x+bw,y+bh),col,2)
            if q in faint:
                x,y=info["pos"][q][int(np.argmax(r[q]))]
                cv2.circle(vis,(x,y),bw+6,(0,0,255),2)
        cv2.putText(vis,f"page {i+1}  correct {tc}/{NQ}  thr {thr:.0f}",(10,25),cv2.FONT_HERSHEY_SIMPLEX,0.7,(0,0,255),2)
        cv2.imencode(".jpg",vis)[1].tofile(os.path.join(chk,f"page_{i+1:03d}.jpg"))
        print(f"صفحه {i+1}: {tc} درست از {NQ}" + ("  ⚠ "+" / ".join(warn) if warn else ""))
    ws.append([]); ws.append(["کلید","",""]+[""]*(len(head)-NQ-3)+[OPT[k] if k else "" for k in KEY])
    ws.append(["", "", karname.double_note(S["double_wrong"],S["neg"]) + (" — درصدها با نمره‌ی منفی" if S["neg"] else " — درصدها بدون نمره‌ی منفی")])
    for c in ws[1]: c.font=Font(bold=True); c.alignment=Alignment(wrap_text=True)
    out=os.path.splitext(pdf)[0]+"_natayej.xlsx"
    try: wb.save(out); print("ذخیره شد:",out)
    except PermissionError: print("فایل",out,"باز است؛ ذخیره نشد.")
    return {"cls":cls,"grade":grade,"key":KEY,"records":RECORDS}

if __name__=="__main__":
    if len(sys.argv)>=2: main(sys.argv[1])
    else:
        import glob
        os.chdir(os.path.dirname(os.path.abspath(__file__)))
        S=karname.load_settings(".")
        files=[f for f in glob.glob("*.pdf") if "پاسخ" in f]
        if not files: print("هیچ فایل پاسخبرگی در این پوشه نیست.")
        allres=[]
        for f in files:
            print("====",f); r=main(f,S)
            if r: allres.append(r)
        try:
            karname.build(allres)
        except Exception as e:
            import traceback; traceback.print_exc(); print("خطا در ساخت کارنامه:",e)
        input("تمام شد. برای بستن Enter بزنید...")
