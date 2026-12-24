from fastapi import FastAPI, HTTPException
from fastapi.responses import HTMLResponse, FileResponse
from pydantic import BaseModel
from pathlib import Path
import json, datetime, pandas as pd
BASE=Path(__file__).resolve().parent; DATA=BASE/'data'; STORE=DATA/'reviews.json'; app=FastAPI(title='ESM R7 Revisión')
def load(): return json.loads((DATA/'r7_cases.json').read_text(encoding='utf-8'))
def reviews(): return json.loads(STORE.read_text(encoding='utf-8')) if STORE.exists() else {}
class Review(BaseModel): case_id:str; status:str; reason:str=''; evidence:str=''; related_document:str=''; analysis:str=''; reviewer:str=''
@app.get('/',response_class=HTMLResponse)
def home(): return (BASE/'dashboard.html').read_text(encoding='utf-8')
@app.get('/api/summary')
def summary(): return load()['summary']
@app.get('/api/cases')
def get_cases(status:str='all',q:str=''):
 d=load()['cases']; rv=reviews(); out=[]
 for x in d:
  z=dict(x); z['review']=rv.get(x['comp'],{}); st=z['review'].get('status',x['status'])
  if status!='all' and st!=status: continue
  if q and q.lower() not in (x['comp']+' '+x['dz_docs']+' '+x['rv_docs']+' '+x['client']).lower(): continue
  z['display_status']=st; out.append(z)
 return out
@app.get('/api/case/{case_id}')
def get_case(case_id:str):
 x=next((x for x in load()['cases'] if x['comp']==case_id),None)
 if not x: raise HTTPException(404,'Compensación no encontrada')
 x['review']=reviews().get(case_id,{}); return x
@app.post('/api/review')
def save_review(r:Review):
 if r.status not in ['Pendiente','En revisión','Justificado','Error confirmado','Sin identificar']: raise HTTPException(400,'Estado no válido')
 d=reviews(); old=d.get(r.case_id,{}); now=datetime.datetime.now().isoformat(timespec='seconds'); hist=old.get('history',[]); hist.append({'status':r.status,'reason':r.reason,'evidence':r.evidence,'related_document':r.related_document,'analysis':r.analysis,'reviewer':r.reviewer,'at':now})
 d[r.case_id]={'status':r.status,'reason':r.reason,'evidence':r.evidence,'related_document':r.related_document,'analysis':r.analysis,'reviewer':r.reviewer,'created_at':old.get('created_at',now),'updated_at':now,'history':hist}; STORE.write_text(json.dumps(d,ensure_ascii=False,indent=2),encoding='utf-8'); return {'ok':True,'review':d[r.case_id]}
@app.get('/api/export')
def export():
 src=BASE/'ESM_R7_Expediente_Conciliacion.xlsx'; out=BASE/'ESM_R7_Expediente_Actualizado.xlsx'; d=reviews(); rows=[{'Doc.compensación':k,**{a:v for a,v in x.items() if a!='history'}} for k,x in d.items()]
 with pd.ExcelWriter(out,engine='openpyxl') as w:
  xls=pd.ExcelFile(src)
  for s in xls.sheet_names: pd.read_excel(src,sheet_name=s).to_excel(w,sheet_name=s,index=False)
  pd.DataFrame(rows).to_excel(w,sheet_name='Dictamenes_manuales',index=False)
  hist=[]
  for k,x in d.items():
   for h in x.get('history',[]): hist.append({'Doc.compensación':k,**h})
  pd.DataFrame(hist).to_excel(w,sheet_name='Historial_dictamenes',index=False)
 return FileResponse(out,filename=out.name)
