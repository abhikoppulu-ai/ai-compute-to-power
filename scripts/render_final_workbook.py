from pathlib import Path
import json, shutil, time
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from artifact_tool import Blob, SpreadsheetFile
src=Path('/mnt/data/AI_Compute_to_Power_Final_Capstone_v1/AI_Compute_to_Power_Final_Capstone_Control_v1.xlsx')
outdir=Path('/mnt/data/AI_Compute_to_Power_Final_Capstone_v1/qa/workbook_render')
if outdir.exists(): shutil.rmtree(outdir)
outdir.mkdir(parents=True)
owb=load_workbook(src,read_only=False,data_only=False)
book=SpreadsheetFile.import_xlsx(Blob.load(src)); results=[]
wide={'03_Workstream_Map','04_Key_Outputs','05_Cross_Stage_Tieouts','06_Red_Team_Issues','07_Artifact_Index','08_Skill_Evidence','09_Interview_Stories','10_Monitoring_Triggers','11_Refresh_Runbook','12_Source_Coverage','13_QA_Checks','14_Data_Dictionary'}
for ws in owb.worksheets:
    name=ws.title; rng=f'A1:{get_column_letter(ws.max_column)}{ws.max_row}'; scale=.46 if name not in wide else .28
    if name=='12_Source_Coverage': scale=.18
    if name=='01_Executive_Dashboard': scale=.40
    blob=book.render({'sheet_name':name,'range':rng,'headers':True,'format':'png','scale':scale}); out=outdir/(name+'.png'); blob.save(out)
    results.append({'kind':'full','sheet':name,'range':rng,'scale':scale,'bytes':out.stat().st_size,'path':str(out)}); print('OK',name,flush=True)
chunks={
'00_ReadMe_close':'00_ReadMe!A1:H36','01_Dashboard_top':'01_Executive_Dashboard!A1:L28','01_Dashboard_charts':'01_Executive_Dashboard!A29:L55',
'02_Gates_top':'02_Gate_Summary!A1:J17','03_Workstreams_left':'03_Workstream_Map!A1:E21','03_Workstreams_right':'03_Workstream_Map!F1:I21',
'04_Outputs':'04_Key_Outputs!A1:F28','05_Tieouts':'05_Cross_Stage_Tieouts!A1:J20','06_Issues_left':'06_Red_Team_Issues!A1:F17','06_Issues_right':'06_Red_Team_Issues!G1:K17',
'07_Artifacts':'07_Artifact_Index!A1:H15','08_Skills':'08_Skill_Evidence!A1:F23','09_Stories_left':'09_Interview_Stories!A1:D13','09_Stories_right':'09_Interview_Stories!E1:G13',
'10_Triggers_left':'10_Monitoring_Triggers!A1:D19','10_Triggers_right':'10_Monitoring_Triggers!E1:H19','11_Runbook':'11_Refresh_Runbook!A1:G20',
'12_Sources_1':'12_Source_Coverage!A1:F36','12_Sources_2':'12_Source_Coverage!G1:L36','12_Sources_3':'12_Source_Coverage!A37:F69','12_Sources_4':'12_Source_Coverage!G37:L69',
'13_QA':'13_QA_Checks!A1:H30','14_Dictionary':'14_Data_Dictionary!A1:F31'}
for label,spec in chunks.items():
    name,rng=spec.split('!',1); blob=book.render({'sheet_name':name,'range':rng,'headers':True,'format':'png','scale':.52}); out=outdir/(label+'.png'); blob.save(out)
    results.append({'kind':'chunk','label':label,'sheet':name,'range':rng,'scale':.52,'bytes':out.stat().st_size,'path':str(out)}); print('OK chunk',label,flush=True)
Path('/mnt/data/AI_Compute_to_Power_Final_Capstone_v1/qa/workbook_render_manifest.json').write_text(json.dumps(results,indent=2),encoding='utf-8')
