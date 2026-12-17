import pandas as pd,json,gzip,base64,re,re as _re,collections
import sys
X=sys.argv[1]  # path to the new Dashboard .xlsx
IN_HTML=sys.argv[2] if len(sys.argv)>2 else 'index.html'      # index.html เดิม (ที่จะใส่ข้อมูลใหม่)
OUT_HTML=sys.argv[3] if len(sys.argv)>3 else 'index_new.html'  # ไฟล์ผลลัพธ์
rd=lambda s:pd.read_excel(X,s,dtype={'CUST_CODE':str,'HOUSE_NO_STD':str,'HOUSE_NO_ACT':str,'PROJ':str,'CONTRACT_TYPE_CODE':str}).fillna({}) 
c,p,f,pr=[rd(s) for s in ['เดือนนี้','เดือนก่อน','ฟ้องปีก่อน','โครงการ']]
# source sheets may contain exact duplicate rows (same contract repeated by the extract) -> drop them, then require CUST_CODE unique
for _n,_d in (('เดือนนี้',c),('เดือนก่อน',p)):
    print('dup rows dropped',_n,int(_d.duplicated().sum()))
c=c.drop_duplicates().reset_index(drop=True);p=p.drop_duplicates().reset_index(drop=True)
assert c.CUST_CODE.is_unique and p.CUST_CODE.is_unique,'CUST_CODE not unique after dropping identical rows'
pr=pr.drop_duplicates('PROJ_CODE').set_index('PROJ_CODE')
sued=set(f.CUST_CODE)
TP={'20':'เช่าซื้อ','50':'เช่า','70':'เช่าจัดประโยชน์','80':'เช่าซื้อ-คบส.'}
M=['M4_M6_PRICE','M7_M12_PRICE','M13_M24_PRICE','MORE24_PRICE']
def S(v):
    if v is None or (isinstance(v,float) and v!=v): return ''
    return str(v).strip()
def num(v):
    try:
        v=float(v);return 0.0 if v!=v else v
    except: return 0.0
def rng(n): return 'ไม่ค้าง' if n<=0 else 'ค้าง 1-2 งวด' if n<=2 else 'ค้าง 3 งวด' if n==3 else 'เกิน 3 งวด'
def ind(r): return 0.0 if S(r['CUST_CODE']) in sued else round(sum(num(r[m]) for m in M),2)
assert set(c.CONTRACT_TYPE_CODE)<=set(TP) and set(p.CONTRACT_TYPE_CODE)<=set(TP)
pd_={S(r['CUST_CODE']):r for _,r in p.iterrows()}
cd_={S(r['CUST_CODE']):r for _,r in c.iterrows()}
def due(x):
    """DUE_PRICE of that month's row (rounded), '' when the row is missing or the value is blank"""
    if x is None: return ''
    v=num(x['DUE_PRICE']) if S(x['DUE_PRICE'])!='' else None
    return '' if v is None else round(v)
def row(r,q,ch):
    """r = this-month row or None, q = previous-month row or None; ch: B both, N new (this month only), X closed (prev only)"""
    base=r if r is not None else q
    j=pr.loc[base['PROJ']]
    per=int(num(r['PERIOD'])) if r is not None else 0
    pp_=int(num(q['PERIOD'])) if q is not None else 0
    return [TP[base['CONTRACT_TYPE_CODE']],S(j['กอง']),S(j['สำนักงาน']),S(base['PROJ_NAME']),S(base['HOUSE_NO_STD']).lstrip('0'),S(base['HOUSE_NO_ACT']),
      S(r['DM_STATUS_NAME']) if r is not None else '',S(q['DM_STATUS_NAME']) if q is not None else '',
      rng(per) if r is not None else '',rng(pp_) if q is not None else '',per,pp_,
      round(num(r['ALL_PRICE'])) if r is not None else 0,round(num(q['ALL_PRICE'])) if q is not None else 0,
      round(ind(r)) if r is not None else 0,round(ind(q)) if q is not None else 0,'ยังไม่ติดตาม','ยังไม่ติดตาม','','',ch,S(base['CUST_CODE']),due(r),due(q)]
DR=[row(r,pd_.get(S(r['CUST_CODE'])),'B' if S(r['CUST_CODE']) in pd_ else 'N') for _,r in c.iterrows()]
DR+=[row(None,q,'X') for k,q in pd_.items() if k not in cd_]
json.dump(DR,open('DR_new.json','w'),ensure_ascii=False)
cnt=collections.Counter(r[20] for r in DR)
print('rows',len(DR),dict(cnt),'curr view',cnt['B']+cnt['N'],'prev view',cnt['B']+cnt['X'])
print('ALL curr',sum(r[12] for r in DR),'sheet',round(c.ALL_PRICE.sum()),'| ALL prev',sum(r[13] for r in DR),'sheet',round(p.ALL_PRICE.sum()))
print('ind curr',sum(r[14] for r in DR),'prev',sum(r[15] for r in DR),'prev sheet by rule',round(sum(ind(r) for _,r in p.iterrows())))
print('X rows debt',sum(r[13] for r in DR if r[20]=='X'),'N rows debt',sum(r[12] for r in DR if r[20]=='N'))

# ====== ใส่ข้อมูลใหม่ + เดือน/วันที่จาก sheet "อธิบาย" ลงใน index.html ======
def norm_th(v):
    """'พ.ย.2569' -> 'พ.ย. 2569', '17 ธ.ค.2569' -> '17 ธ.ค. 2569'"""
    v=re.sub(r'\s+',' ',S(v))
    return re.sub(r'(\.)\s*(\d{4})$',r'\1 \2',v)
try:
    ex=pd.read_excel(X,'อธิบาย',header=None,dtype=str)
    # แถว 1 = หัวคอลัมน์ (เดือนนี้ / เดือนก่อน / เดือน DUE / วันที่ UPDATE) แถว 2 = ค่า — หาตามชื่อหัวคอลัมน์
    hdr=[S(x) for x in ex.iloc[0].tolist()]
    def cell(name):
        for i,h in enumerate(hdr):
            if h.replace(' ','').upper()==name.replace(' ','').upper(): return norm_th(ex.iloc[1,i])
        return ''
    M_CUR,M_PREV,M_DUE,UPD=cell('เดือนนี้'),cell('เดือนก่อน'),cell('เดือนDUE'),cell('วันที่UPDATE')
    assert M_CUR and M_PREV and M_DUE and UPD,('อ่านค่าจาก sheet อธิบาย ไม่ครบ',M_CUR,M_PREV,M_DUE,UPD)
    print('อธิบาย: เดือนนี้',M_CUR,'| เดือนก่อน',M_PREV,'| due',M_DUE,'| วันที่ UPDATE',UPD)
except Exception as e:
    print('⚠️ อ่าน sheet "อธิบาย" ไม่สำเร็จ ->',e,'(จะไม่แก้ป้ายเดือน/วันที่ในหน้า)');M_CUR=M_PREV=M_DUE=UPD=''

h=open(IN_HTML,encoding='utf-8').read()
blob=base64.b64encode(gzip.compress(json.dumps(DR,ensure_ascii=False,separators=(',',':')).encode('utf-8'),9,mtime=0)).decode()
assert len(re.findall(r'const DB64="[^"]*"',h))==1
h=re.sub(r'const DB64="[^"]*"',lambda m:'const DB64="'+blob+'"',h,count=1)
if M_CUR:
    # ตัวแปรเดือนที่แชทบอทและหน้าเว็บใช้
    h,n=re.subn(r"const CHAT_MONTHS=\{[^}]*\};","const CHAT_MONTHS={cur:'%s',prev:'%s',due:'%s'};"%(M_CUR,M_PREV,M_DUE),h,count=1);assert n==1
    # ป้ายหัวหน้า: เดือนนี้ + วันที่อัปเดตข้อมูล
    new_badges='<span class="hbg" id="hbMonth">%s</span><span class="hbg" id="hbDate">ข้อมูล ณ %s</span>'%(M_CUR,UPD)
    h,n=re.subn(r'<span class="hbg" id="hbMonth">[^<]*</span><span class="hbg" id="hbDate">[^<]*</span>',new_badges,h,count=1)
    if n==0:
        h,n=re.subn(r'(<span class="hbg">[\d,]+ รายการ</span>)<span class="hbg">[^<]*</span>',lambda m:m.group(1)+new_badges,h,count=1);assert n==1,'ไม่พบป้ายเดือนที่หัวหน้า'
    # คอมเมนต์อธิบายความหมาย (ไม่กระทบการทำงาน)
    h=re.sub(r'เดือนนี้ = [^\n(]*\(ปิดงวดสิ้นเดือน\), เดือนก่อน = [^;\n]*;','เดือนนี้ = %s (ปิดงวดสิ้นเดือน), เดือนก่อน = %s;'%(M_CUR,M_PREV),h,count=1)
    h=re.sub(r'due_price = ยอดตั้งหนี้ [^\n(]*\(เดือนยังไม่จบ\)','due_price = ยอดตั้งหนี้ %s (เดือนยังไม่จบ)'%M_DUE,h,count=1)
# ส่งชื่อเดือนไปให้ Apps Script ใช้ใน prompt (ไม่ต้องแก้ GS ทุกเดือน)
if 'contents:chatHist,months:CHAT_MONTHS' not in h:
    old="body:JSON.stringify({pw:chatPw,contents:chatHist})"
    assert h.count(old)==1
    h=h.replace(old,"body:JSON.stringify({pw:chatPw,contents:chatHist,months:CHAT_MONTHS})")
open(OUT_HTML,'w',encoding='utf-8').write(h)
print('เขียนไฟล์',OUT_HTML,len(h),'ตัวอักษร  DB64',len(blob))
