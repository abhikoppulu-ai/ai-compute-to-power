from pathlib import Path
import json, sys
from openpyxl import load_workbook
from artifact_tool import Blob, SpreadsheetFile
base=Path('/mnt/data/AI_Compute_to_Power_Final_Capstone_v1')
src=base/'AI_Compute_to_Power_Final_Capstone_Control_v1_precalc.xlsx'
final=base/'AI_Compute_to_Power_Final_Capstone_Control_v1.xlsx'
qa_path=base/'qa/final_workbook_qa.json'
book=SpreadsheetFile.import_xlsx(Blob.load(src)); book.recalculate(); SpreadsheetFile.export_xlsx(book).save(final)
fwb=load_workbook(final,data_only=False,read_only=False); vwb=load_workbook(final,data_only=True,read_only=False)
errors={'#REF!','#DIV/0!','#VALUE!','#N/A','#NAME?','#NUM!','#NULL!','#SPILL!'}
formula_errors=[]; value_errors=[]; formulas=[]; comments=0
for ws in fwb.worksheets:
    for row in ws.iter_rows():
        for c in row:
            if c.comment: comments+=1
            if c.data_type=='f' or (isinstance(c.value,str) and c.value.startswith('=')):
                formulas.append(f'{ws.title}!{c.coordinate}')
                if any(t in str(c.value) for t in errors): formula_errors.append(f'{ws.title}!{c.coordinate}:{c.value}')
for ws in vwb.worksheets:
    for row in ws.iter_rows():
        for c in row:
            if c.data_type=='e' or (isinstance(c.value,str) and c.value in errors): value_errors.append(f'{ws.title}!{c.coordinate}:{c.value}')
qa=vwb['13_QA_Checks']; rows=[]
for r in range(5,30):
    rows.append({'id':qa.cell(r,1).value,'control':qa.cell(r,2).value,'result':qa.cell(r,4).value,'status':qa.cell(r,7).value})
summary={'sheet_count':len(vwb.sheetnames),'sheets':vwb.sheetnames,'formula_count':len(formulas),'comment_count':comments,'formula_errors':formula_errors,'value_errors':value_errors,'qa_rows':rows,'file_bytes':final.stat().st_size}
qa_path.write_text(json.dumps(summary,indent=2,default=str),encoding='utf-8')
print(json.dumps(summary,indent=2,default=str))
fail=[]
if formula_errors: fail.append('formula_errors')
if value_errors: fail.append('value_errors')
if any(x['status']!='PASS' for x in rows): fail.append('qa_status')
if fail: print('FAIL',fail,file=sys.stderr); sys.exit(2)
