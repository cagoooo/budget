import sys,re,json,openpyxl
# 用法：py -3.12 tools/update_agency_items.py [子目xlsx路徑] [輸出js路徑]
# 不給參數時直接讀會計室共用資料夾的最新子目表
DEFAULT_SRC = '//10.36.180.2/行政聯繫/810會計室/石門各式表單/01會計子目(請先打開本表-再開啟動支單).xlsx'
import os
DEFAULT_DST = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'js', 'agency-items.js')
src = sys.argv[1] if len(sys.argv) > 1 else DEFAULT_SRC
dst = sys.argv[2] if len(sys.argv) > 2 else DEFAULT_DST
ws=openpyxl.load_workbook(src,data_only=True)['預算外選單資料來源']
rows=list(ws.iter_rows(values_only=True)); hdr=rows[0]
data={}; total=0
for j,h in enumerate(hdr):
    if j==0 or not h: continue
    items=[]
    for r in rows[1:]:
        v=r[j] if j<len(r) else None
        if v in (None,0,''): continue
        s=re.sub(r'\s+',' ',str(v)).strip()
        if not s or re.fullmatch(r'[A-Z]\d{5}',s): continue   # 只有編號的空格
        if s not in items: items.append(s)
    data[str(h).strip()]=items; total+=len(items)
js=('/**\n * 代收代辦 一級／二級科目選單資料\n'
    ' * 來源：會計室「01會計子目(請先打開本表-再開啟動支單).xlsx」→ 預算外選單資料來源\n'
    ' * 由 tools/update_agency_items.py 自動產生，請勿手動編輯；會計室更新子目後重跑該腳本即可。\n */\n'
    'window.AGENCY_CATEGORIES = '+json.dumps(data,ensure_ascii=False,indent=4)+';\n')
open(dst,'w',encoding='utf-8',newline='\n').write(js)
sys.stdout.reconfigure(encoding='utf-8')
print({k:len(v) for k,v in data.items()}, 'total', total)
