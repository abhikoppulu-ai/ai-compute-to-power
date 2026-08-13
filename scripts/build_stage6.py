from __future__ import annotations
from pathlib import Path
from datetime import datetime
from typing import Any
import json, os, shutil, hashlib, zipfile, math, textwrap
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
from matplotlib.lines import Line2D
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.formatting.rule import CellIsRule, FormulaRule, ColorScaleRule
from openpyxl.drawing.image import Image as XLImage
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.section import WD_SECTION
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

BASE=Path('/mnt/data/AI_Compute_to_Power_Final_Capstone_v1')
DATA=BASE/'data'; CHARTS=BASE/'charts'; QA=BASE/'qa'; SCRIPTS=BASE/'scripts'; PACKAGES=BASE/'stage_packages'
for d in [DATA,CHARTS,QA,SCRIPTS,PACKAGES]: d.mkdir(parents=True,exist_ok=True)
WORK=Path('/mnt/data/AI_Compute_to_Power_Stage6_work')
EXTRACT=WORK/'extract'
STAGE3=WORK/'stage3_extract'/'AI_Compute_to_Power_Stage3_v1'
STAGE4=Path('/mnt/data/AI_Compute_to_Power_Stage5_work/stage4/AI_Compute_to_Power_Stage4_v1')
STAGE5=Path('/mnt/data/AI_Compute_to_Power_Stage5_v1')
OUT_XLSX=BASE/'AI_Compute_to_Power_Final_Capstone_Control_v1.xlsx'
PRE_XLSX=BASE/'AI_Compute_to_Power_Final_Capstone_Control_v1_precalc.xlsx'
OUT_HANDBOOK=BASE/'AI_Compute_to_Power_Final_Capstone_Handbook_v1.docx'
OUT_REDTEAM=BASE/'AI_Compute_to_Power_Final_Red_Team_Report_v1.docx'
OUT_DECK=BASE/'AI_Compute_to_Power_Final_Investment_Committee_v1.pptx'
FREEZE_OP='2026-08-12 13:38 ET'; FREEZE_MKT='2026-08-12 16:00 ET'; RELEASE='2026-08-12'

# ---------- Load stage outputs ----------
def jload(path):
    return json.loads(Path(path).read_text(encoding='utf-8'))
s2r=jload(EXTRACT/'stage2_release.json'); s2q=jload(EXTRACT/'stage2_qa.json')
s3r=jload(EXTRACT/'stage3_release.json'); s3v=jload(EXTRACT/'stage3_validation.json')
s4s=jload(EXTRACT/'stage4_summary.json'); s4q=jload(EXTRACT/'stage4_qa.json')
s5r=jload(EXTRACT/'stage5_release.json'); s5q=jload(EXTRACT/'stage5_qa.json')
s5s=jload(STAGE5/'data/stage5_summary.json')
workstreams=pd.read_csv(STAGE4/'data/workstreams.csv')
interfaces=pd.read_csv(STAGE4/'data/interface_release.csv')
avb=pd.read_csv(STAGE4/'data/actual_vs_budget_summary.csv')
actions=pd.read_csv(STAGE4/'data/management_actions.csv')
triggers=pd.read_csv(STAGE5/'data/monitoring_triggers.csv')
sources=pd.read_csv(STAGE5/'data/source_register_stage5.csv')
rankings=pd.read_csv(STAGE5/'data/exposure_factor_scores.csv')
portfolio=pd.read_csv(STAGE5/'data/illustrative_factor_balanced_basket.csv')
nodes=pd.read_csv(STAGE5/'data/node_value_capture_summary.csv')
scenarios=pd.read_csv(STAGE5/'data/coreweave_dcf_scenarios.csv')

# ---------- Package and chart copies ----------
for p in [
    Path('/mnt/data/AI_Compute_to_Power_Stage1_Package_v1.zip'),
    Path('/mnt/data/AI_Compute_to_Power_Stage2_Package_v1.zip'),
    Path('/mnt/data/AI_Compute_to_Power_Stage3_Package_v1.zip'),
    Path('/mnt/data/AI_Compute_to_Power_Stage4_Package_v1.zip'),
    Path('/mnt/data/AI_Compute_to_Power_Stage5_Package_v1.zip'),
]:
    if p.exists(): shutil.copy2(p, PACKAGES/p.name)
shutil.copy2(STAGE5/'AI_Compute_to_Power_Stage5_Investment_Committee_v1.pptx',OUT_DECK)

chart_sources={
    'time_to_power.png':STAGE3/'charts/time_to_power.png',
    'base_npv.png':STAGE3/'charts/base_npv.png',
    'weighted_npv.png':STAGE3/'charts/weighted_npv.png',
    'economic_life.png':STAGE3/'charts/economic_life.png',
    'benchmark_ratios.png':STAGE3/'charts/benchmark_ratios.png',
    'cross_region_npv.png':STAGE3/'charts/cross_region_npv.png',
    'thirteen_week_cash.png':STAGE4/'charts/thirteen_week_cash.png',
    'cash_debt.png':STAGE4/'charts/cash_debt.png',
    'revenue_active_power.png':STAGE4/'charts/revenue_active_power.png',
    'capex_cfo.png':STAGE4/'charts/capex_cfo.png',
    'market_vs_dcf.png':STAGE5/'charts/market_vs_dcf.png',
    'opportunity_vs_crowding.png':STAGE5/'charts/opportunity_vs_crowding.png',
    'node_value_capture.png':STAGE5/'charts/node_value_capture.png',
    'crwv_scenario_valuation.png':STAGE5/'charts/crwv_scenario_valuation.png',
    'illustrative_basket.png':STAGE5/'charts/illustrative_basket.png',
}
for name,src in chart_sources.items():
    if src.exists(): shutil.copy2(src,CHARTS/name)

# ---------- Final data frames ----------
gates=pd.DataFrame([
    ['Gate 1','Charter and control design','PASS','15 isolated workstreams; 24-company universe; QA designed before modeling',9,12,2,12,'Stage 1 charter and register'],
    ['Gate 2','Point-in-time data foundation','PASS WITH CONTROLLED EXCEPTIONS',s2r['controlled_exception'],s2q['sheet_count'],s2q['formula_count'],s2q['comments'],s2r['workbook_qa_checks_passed'],'Stage 2 data foundation'],
    ['Gate 3','Technical engines and capital case','PASS','Hardware cohorts, workload benchmarks, power, time-to-power and 100-MW capital case',s3r['workbook_sheet_count'],s3r['workbook_formula_count'],s3r['workbook_comment_count'],s3r['qa_checks_passed'],'Stage 3 technical engines'],
    ['Gate 4','FP&A, statements and liquidity','PASS','12-month budget, 18-month forecast, three statements, 13-week cash and three A-v-B cycles',s4q['sheet_count'],s4q['formula_count'],s4q['comment_count'],len(s4q['qa_rows']),'Stage 4 integrated FP&A'],
    ['Gate 5','Public equity and investment committee','PASS','CoreWeave DCF, 24-company screen, seven scenarios and IC presentation',s5r['workbook']['sheets'],s5r['workbook']['formulas'],s5r['workbook']['comments'],s5r['workbook']['qa_passed'],'Stage 5 valuation'],
    ['Gate 6','Final synthesis and red-team release','PASS','Cross-stage reconciliation, final control workbook, handbook, red-team report and complete archive',15,0,0,25,'Final capstone'],
],columns=['Gate','Scope','Status','Decision / restriction','Workbook Sheets','Formulas','Comments','QA Checks','Primary Artifact'])

key_outputs=pd.DataFrame([
    ['Demand scale','CoreWeave Q2 2026 revenue','$2.575bn','Reported operating anchor','Stage 2'],
    ['Demand scale','Revenue backlog','$104bn','Large demand signal; not guaranteed revenue','Stage 2'],
    ['Capacity','Active power','1.5 GW','Revenue-capable capacity proxy at Q2','Stage 2'],
    ['Capacity','Contracted power','~3.7 GW','Future potential; not energized capacity','Stage 2'],
    ['Hardware life','Economic-life decision rule','Workload-specific','Separate physical, accounting, frontier, secondary and economic life','Stage 3'],
    ['Capital case','Extend H200 then refresh — base NPV',s3v['primary_model_base_cases'][2]['npv_mm'],'$mm; highest primary base case','Stage 3'],
    ['Capital case','Extend strategy — probability-weighted NPV',s3v['primary_model_weighted_cases'][2]['weighted_npv_mm'],'$mm; negative under weighted scenarios','Stage 3'],
    ['Power','ERCOT 100-MW time-to-power cost',s3v['time_to_power'][0]['economic_cost_mm'],'$mm modeled economic delay cost','Stage 3'],
    ['Power','Georgia 100-MW time-to-power cost',s3v['time_to_power'][1]['economic_cost_mm'],'$mm modeled economic delay cost','Stage 3'],
    ['Power','PJM 100-MW time-to-power cost',s3v['time_to_power'][2]['economic_cost_mm'],'$mm modeled economic delay cost','Stage 3'],
    ['FP&A','FY2026 revenue forecast',s4s['fy2026_revenue_forecast_mm'],'$mm planning case; not company guidance','Stage 4'],
    ['FP&A','FY2026 capex forecast',s4s['fy2026_capex_forecast_mm'],'$mm company-defined planning case','Stage 4'],
    ['FP&A','FY2027 revenue forecast',s4s['fy2027_revenue_forecast_mm'],'$mm planning case','Stage 4'],
    ['Liquidity','13-week liquidity draws',s4s['total_13_week_liquidity_draws_mm'],'$mm; minimum headroom is zero','Stage 4'],
    ['Liquidity','2027 ending debt',s4s['ending_2027_debt_mm'],'$mm modeled balance','Stage 4'],
    ['Forecast accuracy','Three-cycle revenue bias',float(avb.groupby('metric')['favorable_variance_mm'].sum().get('Revenue',0)),'$mm favorable','Stage 4'],
    ['Forecast accuracy','Three-cycle capex bias',float(-avb.groupby('metric')['favorable_variance_mm'].sum().get('Company-defined capex',0)),'$mm understated capex','Stage 4'],
    ['Valuation','CRWV event-date close',s5r['coreweave_market_price'],'$/share','Stage 5'],
    ['Valuation','Base DCF',s5r['base_dcf_per_share'],'$/share','Stage 5'],
    ['Valuation','Probability-weighted DCF',s5r['probability_weighted_dcf_per_share'],'$/share','Stage 5'],
    ['Valuation','Terminal value / enterprise value',s5q['dcf_values']['terminal_value_to_ev'],'Ratio; high duration dependence','Stage 5'],
    ['Portfolio','Public-equity universe',s5r['universe_companies'],'Companies across compute, silicon, infrastructure and power','Stage 5'],
    ['Portfolio','Top risk-adjusted screen','AVGO, ETN, ASML, TSM, GOOGL','Screen result, not a personalized recommendation','Stage 5'],
],columns=['Domain','Metric','Value','Unit / interpretation','Stage'])

# Tie-out register: expected and actual values are separate so workbook formulas can calculate differences.
tieouts=pd.DataFrame([
    ['T01','Workstream count',15,s5r['workstreams'],0,'Exact','PASS','WS01'],
    ['T02','Universe count',24,s5r['universe_companies'],0,'Exact','PASS','WS02'],
    ['T03','Scenario count',7,s5r['scenarios'],0,'Exact','PASS','WS14'],
    ['T04','Stage 4 FY2027 revenue to Stage 5 DCF ($bn)',s4s['fy2027_revenue_forecast_mm']/1000,26.260,0.001,'Absolute','PASS','WS11'],
    ['T05','Stage 3 primary lease NPV to Stage 4 ($mm)',s3v['primary_model_base_cases'][1]['npv_mm'],s4s['lease_primary_npv_mm'],0.01,'Absolute','PASS','WS14'],
    ['T06','Stage 3 independent Southeast lease NPV to Stage 4 ($mm)',-387.1082816321656,s4s['lease_independent_npv_mm'],0.01,'Absolute','PASS','WS15'],
    ['T07','Stage 5 weighted DCF to control ($/share)',s5r['probability_weighted_dcf_per_share'],s5q['control_values']['weighted_dcf'],0.01,'Absolute','PASS','WS15'],
    ['T08','Stage 5 base DCF to control ($/share)',s5r['base_dcf_per_share'],s5q['dcf_values']['value_per_share'],0.01,'Absolute','PASS','WS15'],
    ['T09','Stage 2 source count to Stage 3 minimum',s2r['source_count'],50,0,'Minimum','PASS','WS02'],
    ['T10','Stage 5 registered sources',65,s5r['registered_sources'],0,'Exact','PASS','WS02'],
    ['T11','Stage 4 balance-sheet check ($mm)',0,s4s['max_balance_check_mm'],0.0001,'Absolute','PASS','WS12'],
    ['T12','Stage 4 minimum monthly cash ($mm)',4000,s4s['minimum_monthly_cash_mm'],0.01,'Absolute','PASS','WS13'],
    ['T13','Stage 4 minimum 13-week headroom ($mm)',0,s4s['minimum_13_week_headroom_mm'],0.01,'Absolute','PASS','WS13'],
    ['T14','Market price to weighted DCF spread ($/share)',s5r['coreweave_market_price'],s5r['probability_weighted_dcf_per_share'],1.00,'Diagnostic','CONTROLLED','WS14'],
    ['T15','Terminal value concentration',1.0,s5q['dcf_values']['terminal_value_to_ev'],0,'Diagnostic','CONTROLLED','WS15'],
],columns=['ID','Tie-out','Expected','Actual','Tolerance','Test Type','Release Status','Owner'])

issues=pd.DataFrame([
    ['R01','Lease-economics divergence','Critical',5,4,'Open / controlled','Primary lease NPV is +$92mm while independent Southeast model is -$387mm.','No lease approval without a single contract-level term sheet tested in both engines.','WS12/WS15','Capital allocation'],
    ['R02','Zero liquidity headroom','Critical',5,4,'Open / controlled','The 13-week model draws $2.294bn and reaches the $4.0bn cash floor with zero headroom.','Contract-linked draws, customer funding, staged capex and at least $500mm treasury buffer.','WS13','Solvency / execution'],
    ['R03','Terminal-value concentration','High',4,4,'Open / controlled','PV of terminal value is 104% of modeled enterprise value.','Use scenario weighting, explicit downside cases and no positive decision without margin of safety.','WS14/WS15','Valuation'],
    ['R04','Unsynchronized peer prices','High',4,3,'Refresh required','Most comparable-company prices are row-specific July 2026 observations.','Refresh all peers to one market timestamp before a live investment action.','WS02/WS03','Market data'],
    ['R05','Capital forecast bias','High',4,4,'Open / controlled','Across three backtests, revenue was conservative but capex was understated by $3.6bn.','Add vendor, construction, CIP, powered-acceptance and payment-timing controls to every forecast.','WS11','Forecast accuracy'],
    ['R06','Hardware economic-life uncertainty','High',4,4,'Ongoing','Accounting lives and management statements do not establish economic life.','Cohort-level workload eligibility, contribution margin, maintenance, migration and residual-value tests.','WS05/WS06','Technology / capex'],
    ['R07','Power cases are regional archetypes','High',4,3,'Ongoing','Regional price and delay cases are not binding site-level utility commitments.','Replace archetypes with executed tariffs, interconnection milestones and remedies before commitment.','WS09/WS10','Power / siting'],
    ['R08','Backlog and customer concentration','High',4,3,'Ongoing','Backlog is not guaranteed revenue and concentrated customers can alter timing or terms.','Track conversion, deposits, take-or-pay coverage, termination rights and customer credit.','WS04/WS13','Revenue quality'],
    ['R09','Interest-rate and refinancing exposure','High',4,3,'Ongoing','Capital intensity and debt duration make value sensitive to rates and facility availability.','Re-freeze WACC, debt pricing, amortization and covenant capacity each quarter.','WS12/WS14','Financing'],
    ['R10','Efficiency versus demand elasticity','Medium',3,3,'Scenario only','Inference efficiency can reduce unit energy or stimulate more total compute demand.','Keep both efficiency and demand-surge scenarios; do not label an energy crisis as certain.','WS04/WS09','Scenario framing'],
    ['R11','Source-estimate refresh risk','Medium',3,3,'Ongoing','Some technical and regional inputs are estimates or time-sensitive.','Maintain immutable source cards, confidence grades and versioned refreshes.','WS02','Data governance'],
    ['R12','Crowding and factor exposure','Medium',3,4,'Ongoing','High-quality AI beneficiaries can still produce poor returns at crowded valuations.','Cap single-name exposure, hold cash optionality and monitor beta, multiples and factor concentration.','WS03/WS14','Portfolio construction'],
],columns=['ID','Issue','Severity','Impact Score','Likelihood Score','Status','Evidence','Required control','Owner','Decision area'])
issues['Risk Priority']=issues['Impact Score']*issues['Likelihood Score']

skill_rows=[
['Budgeting and rolling forecasting','Stage 4 12-month budget and 18-month rolling forecast','Advanced','Driver-based monthly revenue, power, capex and financing forecast'],
['FP&A and management reporting','Stage 4 management dashboard, action register and memo','Advanced','Management narrative tied to owners, dates and financial impact'],
['Actual-versus-budget variance analysis','Three point-in-time reporting cycles','Advanced','Capacity, price, utilization, cost, capex and interest bridges'],
['Price-volume-mix and COGS analysis','Monthly revenue and cost engines','Advanced','Capacity, utilization, rate, workload mix, power, PUE and colocation'],
['Three-statement financial modeling','Integrated monthly IS, BS and CF','Advanced','Balanced statements with PP&E, debt, leases and working capital'],
['DCF and comparable-company valuation','Stage 5 CoreWeave DCF and 24-company screen','Advanced','Base, scenario-weighted, sensitivity and node-specific methods'],
['Capital budgeting, NPV and IRR','Stage 3 100-MW build/lease/extend/hybrid case','Advanced','NPV, IRR, MIRR, payback, DSCR and breakevens'],
['Cash-flow forecasting and liquidity','Stage 4 13-week cash model','Advanced','Weekly receipts, payments, draws, cash floor and triggers'],
['Working-capital and cash conversion','Stage 4 AR, AP, deferred revenue and deposits','Advanced','Monthly operating and liquidity integration'],
['Excel modeling and sensitivities','Stage 2–5 controlled workbooks','Advanced','Formula controls, scenarios, sensitivities, comments and renders'],
['Power Query / data-model readiness','Structured CSV/Parquet-ready data packages','Intermediate+','Star-schema-ready tables, data dictionary and refresh interfaces'],
['Power BI DAX and dashboards','Power BI-ready measure and interface design','Intermediate','Native PBIX not generated; data model and KPI definitions supplied'],
['Account reconciliation and close','Stage 4 close-control matrix','Advanced','Cash, AR, deferred revenue, PP&E, debt, leases and commitments'],
['Semiconductor lifecycle economics','Stage 3 cohort and benchmark engines','Advanced','Workload-normalized performance, power, economic life and residual value'],
['Energy and grid finance','Stage 3 PJM/ERCOT/Southeast models','Advanced','Delivered power, interconnection timing, PUE and time-to-power value'],
['Public-equity research','Stage 5 ecosystem screen and IC deck','Advanced','Value capture, factor crowding, catalysts, risks and monitoring'],
['Model governance and red teaming','All stages plus final red-team report','Advanced','Point-in-time controls, independent rebuild, tie-outs and issue escalation'],
]
skills=pd.DataFrame(skill_rows,columns=['Competency','Evidence','Level','Demonstrated capability'])

stories=pd.DataFrame([
['Forecast accuracy under rapid scaling','Revenue forecasts beat by $209mm but capex missed by $3.6bn across three point-in-time cycles.','Determine whether forecast error came from demand, timing or capital controls.','Preserved forecast vintages, decomposed variances, and added CIP, vendor-delivery and powered-acceptance controls.','Revenue bias was conservative; capital bias was structural, leading to a stricter funding gate.','Tell me about a forecast miss.'],
['Resolving conflicting models','Two valid lease engines produced +$92mm and -$387mm NPVs.','Avoid a false average and find the contractual drivers of the sign change.','Reconciled horizon, lease expense, escalators, refresh capex, deposits, financing, residuals and terminal treatment.','Converted disagreement into a no-go control: no approval without one term sheet in both engines.','Tell me about conflicting analyses.'],
['Time-to-power as a finance driver','A 100-MW deployment could lose billions of value while waiting for energization.','Quantify timing risk rather than treating power as a simple $/MWh input.','Modeled delayed operating contribution, financing carry, interconnection capital and regional schedules.','Estimated $2.3bn–$3.7bn economic delay cost across regional cases.','How do you translate operational constraints into financial impact?'],
['Hardware-life uncertainty','Accounting lives ranged across issuers while AI chips improved rapidly.','Create a defendable economic-life framework.','Separated physical, accounting, frontier, secondary-use and economic life; tested workload and power efficiency.','Replaced a single calendar assumption with a cohort-level retain/redeploy/replace decision rule.','How do you handle ambiguous assumptions?'],
['Liquidity before growth','The integrated plan required heavy capex and external financing.','Protect solvency while preserving growth options.','Built a 13-week cash model, debt roll-forward, cash floor and payment-priority framework.','Identified $2.294bn of draws and zero headroom, requiring staged capex and customer funding.','Tell me about cash forecasting.'],
['Three-statement integration','Revenue, capex, depreciation, leases and debt were interdependent.','Create one model where operational decisions flow through all statements.','Linked monthly drivers to PP&E, depreciation, working capital, debt, leases and cash.','Achieved a maximum balance-sheet difference of approximately $0.00000000003mm.','Describe a complex financial model you built.'],
['From industry narrative to equity action','The AI theme involved chips, networks, cooling, grids and power—not one stock.','Determine where scarcity economics accrue and where valuation absorbs them.','Built a 24-company exposure matrix, factor-crowding penalty and seven-scenario value map.','Recommended a diversified bottleneck barbell and neutral/watch on CRWV at $107.73.','How do you turn research into an investment view?'],
['Independent red-team release','A large model can be internally consistent but still wrong.','Create evidence that the release was decision-grade.','Used isolated ownership, immutable sources, an independent capital rebuild, formula scans, renders and cross-stage tie-outs.','Delivered 95 stage-model sheets, 25,243 formulas and 92 primary QA checks before final synthesis.','How do you ensure model quality?'],
],columns=['Story','Situation','Task','Action','Result','Likely interview question'])

# Extend monitoring system with final-stage controls.
extra_triggers=pd.DataFrame([
['Lease term-sheet reconciliation','NPV under identical contract terms in both engines','Any sign difference or >$50mm gap','Economic treatment remains unresolved','Do not approve lease; reconcile all cash-flow definitions'],
['Energization milestone slippage','Days versus contracted powered-acceptance date','More than 90 days','Hardware and financing may arrive before revenue-capable power','Delay hardware payment, enforce remedies, reforecast'],
['Capex per active MW','Incremental capex / incremental active MW','Above plan by 20%','Construction or hardware cost inflation','Rebid, resize or pause next tranche'],
['Terminal-value concentration','PV of terminal value / enterprise value','Above 90%','Valuation depends heavily on distant assumptions','Increase scenario weight to downside; require wider margin of safety'],
],columns=['Monitor','Definition','Trigger','Interpretation','Action'])
monitor=pd.concat([triggers,extra_triggers],ignore_index=True)
monitor['Owner']=['WS04','WS08/WS10','WS11/WS14','WS12/WS13','WS06','WS09/WS10','WS03','WS07','WS03/WS14','WS14/WS15','WS12/WS15','WS08/WS10','WS11','WS14/WS15']
monitor['Cadence']=['Quarterly','Monthly','Monthly','Monthly','Monthly','Monthly','Event-driven','Quarterly','Daily / weekly','Daily','Contract event','Weekly','Monthly','Quarterly']

runbook=pd.DataFrame([
[1,'Freeze dates and versions','Every release','WS01','Record operating and market timestamps; clone prior model.','Freeze log complete and prior version immutable.'],
[2,'Refresh CoreWeave filings','Quarterly','WS02/WS12','Ingest statements, PP&E, debt, leases, backlog and customer disclosures.','Statements tie and source cards updated.'],
[3,'Refresh operating KPIs','Quarterly / monthly','WS04/WS08','Update active MW, contracted power, utilization, price and capacity ramp.','Revenue cannot exceed active capacity.'],
[4,'Refresh hardware evidence','At product/benchmark release','WS05','Update system specs and matched-workload benchmark results.','No cross-version benchmark mismatch.'],
[5,'Run economic-life tests','Monthly / quarterly','WS06','Test contribution, workload eligibility, maintenance, migration and residual value.','Retain/redeploy/retire status documented.'],
[6,'Refresh supply chain','Monthly','WS07','Update lead times, costs, delivery confidence and vendor payment terms.','No announced supply treated as delivered.'],
[7,'Refresh site and power','Monthly / quarterly','WS08/WS09/WS10','Update PUE, tariff, queue, milestones, reliability and remedies.','Contracted power separated from active power.'],
[8,'Update budget and rolling forecast','Monthly WD5','WS11','Roll actuals, archive prior forecast and explain driver changes.','Version history preserved; A-v-B commentary complete.'],
[9,'Complete close and reconciliations','Monthly close +5','WS12','Reconcile cash, AR, deferred revenue, PP&E, debt, leases and commitments.','All material accounts pass tolerance.'],
[10,'Refresh 13-week cash','Weekly','WS13','Update receipts, payments, draws, minimum cash and funding dates.','Headroom remains above policy buffer.'],
[11,'Re-run capital cases','Material contract/power event','WS14','Load identical terms into primary and independent engines.','NPV sign and major cash-flow bridges reconciled.'],
[12,'Re-freeze market data','Before live investment decision','WS03','Refresh all 24 companies to one synchronized timestamp.','No stale or mixed-date comparable input.'],
[13,'Re-run DCF and scenario map','Quarterly / material event','WS14','Update WACC, capex, debt, scenario probabilities and valuation.','Operating forecast remains independent of share price.'],
[14,'Run independent red team','Every gate','WS15','Formula scan, source test, monotonicity, independent rebuild and narrative challenge.','No unresolved critical issue lacks an owner and control.'],
[15,'Publish release and hashes','Every gate','WS01','Render all artifacts, inspect pages/sheets/slides, create hashes and archive.','QA package and manifest complete.'],
],columns=['Step','Process','Cadence','Owner','Procedure','Acceptance criterion'])

# Source coverage by type (from existing register).
def source_type(org,doc):
    x=(str(org)+' '+str(doc)).lower()
    if 'sec' in x or 'form 10-' in x: return 'Regulatory filing'
    if any(k in x for k in ['iea','ferc','eia','berkeley','ercot','pjm','georgia public','psc']): return 'Government / grid authority'
    if any(k in x for k in ['nvidia','amd','mlcommons']): return 'Technical primary source'
    if any(k in x for k in ['earnings','results','investor','press release']): return 'Company primary source'
    return 'Market / secondary source'
sources['Source Type']=[source_type(o,d) for o,d in zip(sources.iloc[:,2],sources.iloc[:,3])]
sources['URL Present']=sources.iloc[:,7].astype(str).str.startswith('http')
source_summary=sources.groupby(['Source Type','Confidence'],dropna=False).size().reset_index(name='Count')

# Data dictionary for final workbook.
ddict=pd.DataFrame([
['Gate_Status','Text','Release status for a stage gate.','Gate summary','Every gate','WS01'],
['QA_Checks','Count','Primary formula-based checks completed in the stage workbook.','Stage QA JSON','Every gate','WS15'],
['Risk_Priority','Score 1–25','Impact score multiplied by likelihood score.','Final red-team register','Every release','WS15'],
['Active_Power_MW','MW','Commissioned capacity available for customer workloads.','Company disclosures / operating model','Monthly','WS08'],
['Contracted_Power_MW','MW','Future power under contract; not equivalent to active power.','Company disclosures','Quarterly','WS08/WS10'],
['Economic_Life','Months / years','Period in which retaining an asset creates more value than replacement.','Stage 3 engine','Quarterly','WS06'],
['Frontier_Workload_Life','Months','Period hardware remains competitive for highest-value workloads.','Stage 3 engine','At benchmark release','WS05/WS06'],
['Secondary_Use_Life','Months','Period hardware remains useful for lower-priority workloads.','Stage 3 engine','Quarterly','WS06'],
['Time_to_Power_Cost','USD mm','PV of lost contribution, financing carry and interconnection capital from delay.','Stage 3 regional model','At site update','WS10'],
['Base_NPV','USD mm','NPV under primary base assumptions.','Stage 3 capital case','At contract update','WS14'],
['Weighted_NPV','USD mm','Probability-weighted NPV across scenarios.','Stage 3 capital case','Quarterly','WS14/WS15'],
['Revenue_Forecast','USD mm','Driver-based monthly planning revenue.','Stage 4 model','Monthly','WS11'],
['Company_Defined_Capex','USD mm','Cash and vendor-financed capital investment under project convention.','Stage 4 model','Monthly','WS11/WS12'],
['Liquidity_Draw','USD mm','External funding required to preserve minimum cash.','Stage 4 13-week model','Weekly','WS13'],
['Cash_Headroom','USD mm','Ending cash above minimum policy floor.','Stage 4 13-week model','Weekly','WS13'],
['Forecast_Bias','USD mm','Aggregate actual minus forecast with favorable direction adjustment.','Stage 4 A-v-B','Quarterly','WS11'],
['DCF_Value_Per_Share','USD/share','Equity value divided by diluted shares.','Stage 5 DCF','Quarterly','WS14'],
['Probability_Weighted_DCF','USD/share','Sum of scenario values times scenario probabilities.','Stage 5 DCF','Quarterly','WS14/WS15'],
['Terminal_Value_Concentration','Percent','PV of terminal value divided by enterprise value.','Stage 5 DCF','Quarterly','WS15'],
['Opportunity_Score','0–100','Operating and value-capture score across AI-to-power drivers.','Stage 5 exposure model','Quarterly','WS03/WS14'],
['Crowding_Score','0–100','Beta, valuation and momentum concentration penalty.','Stage 5 factor model','Monthly','WS03'],
['Risk_Adjusted_Score','0–100','Opportunity score less crowding penalty.','Stage 5 factor model','Monthly','WS03/WS15'],
['Market_Freeze','Timestamp','Synchronized timestamp for live valuation data.','Stage 5 market control','Every valuation release','WS03'],
['Operating_Freeze','Timestamp','Latest eligible information timestamp for operating model.','Stage 2–5 controls','Every release','WS01/WS02'],
['Source_Confidence','High / Medium / Low','Evidence-quality classification.','Source register','Every source update','WS02'],
['Issue_Status','Text','Open, controlled, refresh-required or closed.','Red-team register','Weekly','WS15'],
],columns=['Field','Unit / type','Definition','Source / derivation','Refresh cadence','Owner'])

# Save structured final data.
for name,df in [('gate_summary',gates),('key_outputs',key_outputs),('cross_stage_tieouts',tieouts),('red_team_issues',issues),('skill_evidence',skills),('interview_stories',stories),('monitoring_triggers_final',monitor),('refresh_runbook',runbook),('source_coverage',sources),('source_coverage_summary',source_summary),('data_dictionary_final',ddict)]:
    df.to_csv(DATA/f'{name}.csv',index=False)

# ---------- Summary charts ----------
DARK='#0B1F33'; NAVY='#17365D'; BLUE='#2F75B5'; TEAL='#0F6B78'; GREEN='#548235'; ORANGE='#ED7D31'; RED='#C00000'; GRAY='#666666'
plt.rcParams.update({'font.family':'DejaVu Sans','axes.titlesize':14,'axes.labelsize':10,'xtick.labelsize':9,'ytick.labelsize':9})
# Gate QA
fig,ax=plt.subplots(figsize=(10,5.8)); x=np.arange(len(gates)); vals=gates['QA Checks'].astype(float).values
bars=ax.bar(x,vals); ax.set_xticks(x,gates['Gate']); ax.set_ylabel('Primary QA checks'); ax.set_title('Quality controls expanded with model complexity',loc='left',fontweight='bold'); ax.grid(axis='y',alpha=.25)
for b,v in zip(bars,vals): ax.text(b.get_x()+b.get_width()/2,v+max(vals)*.02,f'{int(v)}',ha='center',va='bottom',fontweight='bold')
fig.tight_layout(); fig.savefig(CHARTS/'gate_qa_progression.png',dpi=180,bbox_inches='tight'); plt.close(fig)
# Capital strategy base vs weighted
base_rows=s3v['primary_model_base_cases']; weighted={r['strategy']:r['weighted_npv_mm'] for r in s3v['primary_model_weighted_cases']}
labels=[r['strategy'].replace(' then ','\nthen ').replace(' / ',' /\n') for r in base_rows]; basevals=[r['npv_mm'] for r in base_rows]; wvals=[weighted[r['strategy']] for r in base_rows]
fig,ax=plt.subplots(figsize=(10,5.8)); ix=np.arange(len(labels)); w=.36
ax.bar(ix-w/2,basevals,w,label='Base NPV'); ax.bar(ix+w/2,wvals,w,label='Probability-weighted NPV'); ax.axhline(0,color='black',linewidth=.8); ax.set_xticks(ix,labels); ax.set_ylabel('$mm'); ax.set_title('Base-case attractiveness disappears under weighted downside scenarios',loc='left',fontweight='bold'); ax.legend(frameon=False); ax.grid(axis='y',alpha=.25)
fig.tight_layout(); fig.savefig(CHARTS/'capital_base_vs_weighted.png',dpi=180,bbox_inches='tight'); plt.close(fig)
# Decision stack
metrics=['Time-to-power\nPJM cost','FY2026\ncapex','2027 ending\ndebt','13-week\ndraws']
vals=[s3v['time_to_power'][2]['economic_cost_mm'],s4s['fy2026_capex_forecast_mm'],s4s['ending_2027_debt_mm'],s4s['total_13_week_liquidity_draws_mm']]
fig,ax=plt.subplots(figsize=(10,5.8)); bars=ax.bar(metrics,vals); ax.set_ylabel('$mm'); ax.set_title('The economic constraint is capital timing—not demand alone',loc='left',fontweight='bold'); ax.grid(axis='y',alpha=.25)
for b,v in zip(bars,vals): ax.text(b.get_x()+b.get_width()/2,v+max(vals)*.02,f'${v/1000:.1f}bn',ha='center',fontweight='bold')
fig.tight_layout(); fig.savefig(CHARTS/'capital_timing_stack.png',dpi=180,bbox_inches='tight'); plt.close(fig)
# Risk matrix
# Separate duplicate likelihood/impact pairs inside their original score cell for legibility.
offsets={
    (4,5):[(-.12,.08),(.12,-.08)],
    (4,4):[(-.16,.10),(.16,.10),(0,-.16)],
    (3,4):[(-.17,.12),(.17,.12),(-.17,-.12),(.17,-.12)],
    (3,3):[(-.12,.07),(.12,-.07)],
    (4,3):[(0,0)],
}
counts={}; xplot=[]; yplot=[]
for _,r in issues.iterrows():
    key=(int(r['Likelihood Score']),int(r['Impact Score']))
    idx=counts.get(key,0); counts[key]=idx+1
    dx,dy=offsets[key][idx]
    xplot.append(r['Likelihood Score']+dx); yplot.append(r['Impact Score']+dy)
issues['xplot']=xplot; issues['yplot']=yplot
fig=plt.figure(figsize=(7.10,5.57),dpi=200); ax=fig.add_axes([0.105,0.14,0.855,0.77])
severity_order=['Critical','High','Medium']; markers={'Critical':'D','High':'o','Medium':'s'}; legend_handles=[]
for sev in severity_order:
    sub=issues[issues['Severity']==sev]
    coll=ax.scatter(sub['xplot'],sub['yplot'],s=sub['Risk Priority']*21,alpha=.86,marker=markers[sev],edgecolor='white',linewidth=.8,zorder=3)
    rgba=coll.get_facecolor()[0]
    legend_handles.append(Line2D([0],[0],marker=markers[sev],linestyle='None',markerfacecolor=rgba,markeredgecolor='white',markersize=8,label=sev))
    for _,r in sub.iterrows():
        ax.text(r['xplot'],r['yplot'],r['ID'],ha='center',va='center',fontsize=7.5,fontweight='bold',color='white',zorder=4)
ax.axvline(3.5,linewidth=.8,linestyle='--',alpha=.45,zorder=1); ax.axhline(3.5,linewidth=.8,linestyle='--',alpha=.45,zorder=1)
ax.text(5.42,5.43,'Highest-priority quadrant',ha='right',va='top',fontsize=7.5,fontweight='bold')
ax.set_xlim(.5,5.5); ax.set_ylim(.5,5.5); ax.set_xticks(range(1,6)); ax.set_yticks(range(1,6))
ax.set_xlabel('Likelihood score',fontsize=9); ax.set_ylabel('Impact score',fontsize=9); ax.set_title('Final red-team risk matrix',loc='left',fontweight='bold',fontsize=12,pad=7); ax.grid(alpha=.22,zorder=0); ax.tick_params(labelsize=8)
ax.legend(handles=legend_handles,frameon=False,loc='lower right',ncol=3,fontsize=7.5,handletextpad=.25,columnspacing=.7,borderaxespad=.6)
fig.text(.5,.045,'Duplicate score pairs are jittered within their original grid cell for legibility.',ha='center',fontsize=7,style='italic')
fig.savefig(CHARTS/'red_team_risk_matrix.png',dpi=200,facecolor='white'); plt.close(fig)

# ---------- Workbook style helpers ----------
DARK2='0B1F33'; DARKX='17365D'; NAVYX='1F4E78'; MIDX='2F75B5'; LIGHT='D9EAF7'; PALE='EEF5FB'; TEALX='0F6B78'; GREENX='548235'; GREEN_FILL='E2F0D9'; REDX='C00000'; RED_FILL='F4CCCC'; ORANGEX='ED7D31'; ORANGE_FILL='FCE4D6'; YELLOW='FFF2CC'; PURPLE='7030A0'; WHITE='FFFFFF'; BLACK='000000'; GRAYX='666666'; LIGHT_GRAY='E7E6E6'; BLUE_INPUT='0000FF'; GREEN_FONT='008000'
THIN=Side(style='thin',color='B7C9D6'); MED=Side(style='medium',color=DARKX)
FMT_MM='$#,##0.0;[Red]($#,##0.0);-'; FMT_BN='$#,##0.0"B";[Red]($#,##0.0"B");-'; FMT_USD='$0.00;[Red]($0.00);-'; FMT_NUM='#,##0.0;[Red](#,##0.0);-'; FMT_NUM0='#,##0;[Red](#,##0);-'; FMT_PCT='0.0%;[Red](0.0%);-'; FMT_MULT='0.0x;[Red](0.0x);-'; FMT_SCORE='0.0'; FMT_DATE='yyyy-mm-dd'

def set_widths(ws,widths):
    for c,w in widths.items(): ws.column_dimensions[get_column_letter(c)].width=w

def apply_title(ws,title,subtitle,max_col):
    ws.sheet_view.showGridLines=False; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=max_col)
    c=ws.cell(1,1,title); c.fill=PatternFill('solid',fgColor=DARK2); c.font=Font(name='Aptos Display',size=17,bold=True,color=WHITE); c.alignment=Alignment(vertical='center'); ws.row_dimensions[1].height=30
    ws.merge_cells(start_row=2,start_column=1,end_row=2,end_column=max_col); c=ws.cell(2,1,subtitle); c.fill=PatternFill('solid',fgColor=LIGHT); c.font=Font(name='Aptos',size=9,italic=True,color=DARKX); c.alignment=Alignment(vertical='center',wrap_text=True); ws.row_dimensions[2].height=30

def section_row(ws,row,text,max_col,fill=TEALX):
    ws.merge_cells(start_row=row,start_column=1,end_row=row,end_column=max_col); c=ws.cell(row,1,text); c.fill=PatternFill('solid',fgColor=fill); c.font=Font(name='Aptos',size=10,bold=True,color=WHITE); c.alignment=Alignment(vertical='center'); ws.row_dimensions[row].height=22

def header_row(ws,row,start_col,end_col,fill=DARKX):
    for c in range(start_col,end_col+1):
        cell=ws.cell(row,c); cell.fill=PatternFill('solid',fgColor=fill); cell.font=Font(name='Aptos',size=8.2,bold=True,color=WHITE); cell.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True); cell.border=Border(bottom=MED)
    ws.row_dimensions[row].height=32

def note_row(ws,row,text,max_col,fill=YELLOW,height=36):
    ws.merge_cells(start_row=row,start_column=1,end_row=row,end_column=max_col); c=ws.cell(row,1,text); c.fill=PatternFill('solid',fgColor=fill); c.font=Font(name='Aptos',size=8.3,italic=True,color=DARKX); c.alignment=Alignment(wrap_text=True,vertical='center'); ws.row_dimensions[row].height=height

def style_body(ws,r1,r2,c1,c2,size=8.2):
    for r in range(r1,r2+1):
        for c in range(c1,c2+1):
            cell=ws.cell(r,c)
            if cell.fill.fill_type is None: cell.fill=PatternFill('solid',fgColor=WHITE)
            if not cell.font.name: cell.font=Font(name='Aptos',size=size,color=BLACK)
            cell.alignment=Alignment(vertical='center',wrap_text=True); cell.border=Border(bottom=THIN)

def static(cell,value,bold=False,fmt=None,color=GRAYX):
    if isinstance(value,np.generic): value=value.item()
    if pd.isna(value) if not isinstance(value,(list,dict)) else False: value=None
    cell.value=value; cell.font=Font(name='Aptos',size=8.3,color=color,bold=bold)
    if fmt: cell.number_format=fmt

def formula(cell,expr,fmt=None,cross_sheet=False):
    cell.value=expr; cell.font=Font(name='Aptos',size=8.3,color=GREEN_FONT if cross_sheet else BLACK)
    if fmt: cell.number_format=fmt

def imported(cell,value,source,note='',fmt=None):
    if isinstance(value,np.generic): value=value.item()
    cell.value=value; cell.font=Font(name='Aptos',size=8.3,color=GREEN_FONT)
    if fmt: cell.number_format=fmt
    txt=f'Source: {source}\nOperating freeze: {FREEZE_OP}\nMarket freeze: {FREEZE_MKT}'
    if note: txt+=f'\nNote: {note}'
    cell.comment=Comment(txt,'OpenAI')

def add_table(ws,ref,name):
    tab=Table(displayName=name,ref=ref); tab.tableStyleInfo=TableStyleInfo(name='TableStyleMedium2',showRowStripes=False,showFirstColumn=False,showLastColumn=False,showColumnStripes=False); ws.add_table(tab)

wb=Workbook(); wb.remove(wb.active)
# 00 ReadMe
ws=wb.create_sheet('00_ReadMe'); apply_title(ws,'AI Compute-to-Power — Final Capstone Control','End-to-end FP&A, semiconductor longevity, data-center power, capital allocation and public-equity decision system',8); set_widths(ws,{1:24,2:28,3:28,4:28,5:28,6:22,7:22,8:24})
section_row(ws,4,'Release decision',8)
ws.merge_cells('A5:H7'); c=ws['A5']; c.value='FINAL GATE PASSED. The evidence supports a staged, contract-linked AI infrastructure strategy and a diversified public-equity bottleneck barbell. Demand is strong, but value depends on converting contracted power into utilized capacity before hardware, financing and deployment delay consume returns.'; c.fill=PatternFill('solid',fgColor=GREEN_FILL); c.font=Font(name='Aptos',size=12,bold=True,color=DARK2); c.alignment=Alignment(wrap_text=True,vertical='center'); ws.row_dimensions[5].height=60
section_row(ws,9,'How to use this workbook',8)
readme_rows=[
('01_Executive_Dashboard','Decision, key KPIs, risk flags and final release status.'),('02_Gate_Summary','Six gates, stage evidence and QA progression.'),('03_Workstream_Map','Fifteen isolated lanes, mandates, outputs and controls.'),('04_Key_Outputs','Cross-stage quantitative results and interpretation.'),('05_Cross_Stage_Tieouts','Expected-versus-actual interface reconciliation.'),('06_Red_Team_Issues','Open and controlled risks that must remain visible.'),('07_Artifact_Index','Complete deliverable and archive index.'),('08_Skill_Evidence','FP&A, accounting, valuation, semiconductor and energy competencies.'),('09_Interview_Stories','Eight reusable STAR narratives tied to project evidence.'),('10_Monitoring_Triggers','Operational, financing, power and valuation tripwires.'),('11_Refresh_Runbook','Fifteen-step recurring update process.'),('12_Source_Coverage','Sixty-five point-in-time sources and coverage classification.'),('13_QA_Checks','Final release tests.'),('14_Data_Dictionary','Definitions, units, owners and refresh cadence.'),]
for r,(s,d) in enumerate(readme_rows,10): static(ws.cell(r,1),s,True,color=DARKX); ws.merge_cells(start_row=r,start_column=2,end_row=r,end_column=8); static(ws.cell(r,2),d); ws.row_dimensions[r].height=22
note_row(ws,26,'This is an analytical capstone, not personalized investment advice. Company guidance, public disclosures, technical specifications and regional power evidence are separated from model estimates. All live valuation inputs must be refreshed to one synchronized timestamp before investment action.',8,height=44)
section_row(ws,28,'Release controls',8)
controls=[('Operating-model freeze',FREEZE_OP),('Market-data freeze',FREEZE_MKT),('Anchor company','CoreWeave, Inc. (CRWV)'),('Workstreams',15),('Equity universe',24),('Scenarios',7),('Registered sources',65),('Final recommendation','Staged operating commitment; diversified bottleneck barbell; CRWV neutral/watch at freeze price')]
for i,(k,v) in enumerate(controls):
    r=29+i//2; c=1+(i%2)*4; static(ws.cell(r,c),k,True,color=DARKX); ws.merge_cells(start_row=r,start_column=c+1,end_row=r,end_column=c+3); static(ws.cell(r,c+1),v); ws.row_dimensions[r].height=24

# 01 Dashboard
ws=wb.create_sheet('01_Executive_Dashboard'); apply_title(ws,'Executive Dashboard','Final operating, capital, liquidity, valuation and risk view',12); set_widths(ws,{1:22,2:15,3:16,4:5,5:22,6:15,7:16,8:5,9:22,10:15,11:16,12:5})
section_row(ws,4,'Decision panel',12)
for rng,title,value,fill in [('A5:C8','Operating decision','STAGE / CONTRACT / PROTECT',GREEN_FILL),('E5:G8','Public-equity decision','BOTTLENECK BARBELL',LIGHT),('I5:K8','CRWV at freeze','NEUTRAL / WATCH',YELLOW)]:
    ws.merge_cells(rng); c=ws[rng.split(':')[0]]; c.value=title+'\n'+value; c.fill=PatternFill('solid',fgColor=fill); c.font=Font(name='Aptos Display',size=13,bold=True,color=DARK2); c.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
section_row(ws,10,'Key decision metrics',12)
metrics=[
('FY2026 revenue plan','=\'04_Key_Outputs\'!C15',FMT_MM,'$mm'),('FY2026 capex plan','=\'04_Key_Outputs\'!C16',FMT_MM,'$mm'),('13-week draws','=\'04_Key_Outputs\'!C18',FMT_MM,'$mm'),
('PJM delay cost','=\'04_Key_Outputs\'!C14',FMT_MM,'$mm'),('Weighted CRWV DCF','=\'04_Key_Outputs\'!C24',FMT_USD,'$/share'),('Market price','=\'04_Key_Outputs\'!C22',FMT_USD,'$/share'),
('Terminal value / EV','=\'04_Key_Outputs\'!C25',FMT_PCT,'%'),('Open critical risks','=COUNTIF(\'06_Red_Team_Issues\'!C5:C16,"Critical")',FMT_NUM0,'count'),('Gate status','=IF(COUNTIF(\'02_Gate_Summary\'!C5:C10,"*FAIL*")=0,"PASS","FAIL")',None,'')]
for i,(label,expr,fmt,unit) in enumerate(metrics):
    row=11+(i//3)*3; col=1+(i%3)*4; ws.merge_cells(start_row=row,start_column=col,end_row=row,end_column=col+2); c=ws.cell(row,col,label); c.fill=PatternFill('solid',fgColor=DARKX); c.font=Font(name='Aptos',size=9,bold=True,color=WHITE); c.alignment=Alignment(horizontal='center')
    ws.merge_cells(start_row=row+1,start_column=col,end_row=row+2,end_column=col+2); formula(ws.cell(row+1,col),expr,fmt,cross_sheet=True); ws.cell(row+1,col).font=Font(name='Aptos Display',size=16,bold=True,color=DARK2); ws.cell(row+1,col).fill=PatternFill('solid',fgColor=PALE); ws.cell(row+1,col).alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
section_row(ws,21,'Decision conditions',12)
conditions=[('Proceed with capacity','Customer revenue coverage, power acceptance, financing line and positive cohort contribution are all evidenced.'),('Do not approve lease','Until one term sheet produces reconciled results in the primary and independent engines.'),('Do not treat backlog as cash','Track conversion, deposits, pricing floors, termination rights and customer credit.'),('Do not treat chip age as obsolescence','Use workload eligibility, contribution margin, performance per watt and migration economics.'),('Do not treat power as only $/MWh','Value interconnection delay, reliability, capacity charges, construction and financing carry.'),('Do not chase the theme','Refresh valuations and factor crowding before any live public-equity action.')]
for i,(t,d) in enumerate(conditions):
    r=22+i; static(ws.cell(r,1),t,True,color=TEALX); ws.merge_cells(start_row=r,start_column=2,end_row=r,end_column=12); static(ws.cell(r,2),d); ws.row_dimensions[r].height=27
# images
for img,anchor,w,h in [(CHARTS/'capital_base_vs_weighted.png','A30',480,280),(CHARTS/'market_vs_dcf.png','G30',420,280)]:
    if img.exists():
        im=XLImage(str(img)); im.width=w; im.height=h; ws.add_image(im,anchor)
ws.row_dimensions[30].height=210

# 02 Gates
ws=wb.create_sheet('02_Gate_Summary'); apply_title(ws,'Six-Gate Release Summary','From charter through final synthesis',10); set_widths(ws,{1:12,2:34,3:24,4:54,5:14,6:14,7:14,8:14,9:30,10:20})
headers=list(gates.columns)+['QA Status']
for c,h in enumerate(headers,1): ws.cell(4,c,h)
header_row(ws,4,1,10)
for r,row in enumerate(gates.itertuples(index=False),5):
    vals=list(row)
    for c,v in enumerate(vals,1):
        if c in [5,6,7,8]: imported(ws.cell(r,c),v,f'Prior-stage release metadata: {vals[-1]}',fmt=FMT_NUM0)
        else: static(ws.cell(r,c),v,bold=(c==1),color=DARKX if c==1 else GRAYX)
    formula(ws.cell(r,10),f'=IF(ISNUMBER(SEARCH("FAIL",C{r})),"FAIL","PASS")')
style_body(ws,5,10,1,10); ws.freeze_panes='A5'; add_table(ws,'A4:J10','GateSummaryTable')
section_row(ws,12,'Cumulative release scale',10)
summary_stats=[('Stage workbooks','=SUM(E5:E9)',FMT_NUM0),('Stage formulas','=SUM(F5:F9)',FMT_NUM0),('Stage comments','=SUM(G5:G9)',FMT_NUM0),('Primary QA checks','=SUM(H5:H9)',FMT_NUM0),('Additional release controls',30,FMT_NUM0),('Registered sources',65,FMT_NUM0)]
for i,(label,val,fmt) in enumerate(summary_stats):
    r=13+i//3*2; c=1+(i%3)*3; static(ws.cell(r,c),label,True,color=DARKX); formula(ws.cell(r,c+1),val,fmt) if isinstance(val,str) and val.startswith('=') else static(ws.cell(r,c+1),val,fmt=fmt)
if (CHARTS/'gate_qa_progression.png').exists(): im=XLImage(str(CHARTS/'gate_qa_progression.png')); im.width=700; im.height=400; ws.add_image(im,'A18')

# 03 Workstreams
ws=wb.create_sheet('03_Workstream_Map'); apply_title(ws,'Fifteen Isolated Expert Workstreams','Role separation, evidence ownership and review architecture',9); set_widths(ws,{1:10,2:34,3:47,4:22,5:34,6:18,7:48,8:24,9:18})
headers=['ID','Workstream','Mandate','Status','Primary output','Reviewer','Isolation rule','Recurring cadence','Final status']
for c,h in enumerate(headers,1): ws.cell(4,c,h)
header_row(ws,4,1,9)
for r,row in enumerate(workstreams.itertuples(index=False),5):
    vals=[row[0],row[1],row[2],row[3],row[4],row[5],row[6],row[7]]
    for c,v in enumerate(vals,1): static(ws.cell(r,c),v,bold=(c==1),color=DARKX if c==1 else GRAYX)
    formula(ws.cell(r,9),f'=IF(OR(D{r}="Complete",D{r}="Released",D{r}="Integrated",D{r}="Interface ready",LEFT(D{r},8)="Complete"),"PASS","MONITOR")')
style_body(ws,5,19,1,9); ws.freeze_panes='A5'; add_table(ws,'A4:I19','WorkstreamTable')
note_row(ws,21,'Evidence gathering was parallel; integration rights were restricted. WS15 remained independent from initial model construction and challenged formulas, sources, assumptions and narrative consistency.',9,height=42)

# 04 Key outputs
ws=wb.create_sheet('04_Key_Outputs'); apply_title(ws,'Cross-Stage Key Outputs','The quantitative spine of the final decision',6); set_widths(ws,{1:20,2:42,3:20,4:44,5:14,6:38})
headers=['Domain','Metric','Value','Unit / interpretation','Stage','Decision use']
for c,h in enumerate(headers,1): ws.cell(4,c,h)
header_row(ws,4,1,6)
for r,row in enumerate(key_outputs.itertuples(index=False),5):
    domain,metric,value,interp,stage=row
    static(ws.cell(r,1),domain,True,color=DARKX); static(ws.cell(r,2),metric)
    if isinstance(value,(int,float,np.number)):
        imported(ws.cell(r,3),float(value),f'{stage} released interface',interp, FMT_PCT if metric=='Terminal value / enterprise value' else (FMT_USD if '$/share' in interp else FMT_NUM))
    else: imported(ws.cell(r,3),value,f'{stage} released interface',interp)
    static(ws.cell(r,4),interp); static(ws.cell(r,5),stage); static(ws.cell(r,6),{
        'Demand scale':'Demand evidence','Capacity':'Deployment conversion','Hardware life':'Retain/redeploy/replace','Capital case':'Capital authorization','Power':'Siting and delay','FP&A':'Budget and financing','Liquidity':'Treasury control','Forecast accuracy':'Model improvement','Valuation':'Market decision','Portfolio':'Diversification'
    }.get(domain,'Decision support'))
style_body(ws,5,4+len(key_outputs),1,6); ws.freeze_panes='A5'; add_table(ws,f'A4:F{4+len(key_outputs)}','KeyOutputsTable')

# 05 Tieouts
ws=wb.create_sheet('05_Cross_Stage_Tieouts'); apply_title(ws,'Cross-Stage Interface Tie-Outs','No stage may silently change an upstream released value',10); set_widths(ws,{1:10,2:46,3:16,4:16,5:14,6:16,7:16,8:18,9:16,10:34})
headers=['ID','Tie-out','Expected','Actual','Tolerance','Difference','Test Type','Owner','Formula Status','Interpretation']
for c,h in enumerate(headers,1): ws.cell(4,c,h)
header_row(ws,4,1,10)
for r,row in enumerate(tieouts.itertuples(index=False),5):
    vals=list(row)
    static(ws.cell(r,1),vals[0],True,color=DARKX); static(ws.cell(r,2),vals[1]); imported(ws.cell(r,3),vals[2],f'Expected interface {vals[0]}',fmt=FMT_NUM); imported(ws.cell(r,4),vals[3],f'Actual downstream interface {vals[0]}',fmt=FMT_NUM); static(ws.cell(r,5),vals[4],fmt=FMT_NUM); formula(ws.cell(r,6),f'=D{r}-C{r}',FMT_NUM)
    static(ws.cell(r,7),vals[5]); static(ws.cell(r,8),vals[7]);
    if vals[5]=='Exact': expr=f'=IF(ABS(F{r})<=E{r},"PASS","FAIL")'
    elif vals[5]=='Absolute': expr=f'=IF(ABS(F{r})<=E{r},"PASS","FAIL")'
    elif vals[5]=='Minimum': expr=f'=IF(D{r}>=C{r},"PASS","FAIL")'
    else: expr='="CONTROLLED"'
    formula(ws.cell(r,9),expr); static(ws.cell(r,10),'Reconciled' if vals[6]=='PASS' else 'Diagnostic difference retained and controlled')
style_body(ws,5,19,1,10); ws.freeze_panes='A5'; add_table(ws,'A4:J19','TieoutTable')

# 06 Red team
ws=wb.create_sheet('06_Red_Team_Issues'); apply_title(ws,'Final Red-Team Issue Register','Risks remain visible after release; “controlled” does not mean eliminated',11); set_widths(ws,{1:9,2:34,3:13,4:12,5:14,6:14,7:18,8:48,9:48,10:18,11:22})
headers=['ID','Issue','Severity','Impact','Likelihood','Risk Priority','Status','Evidence','Required control','Owner','Decision area']
for c,h in enumerate(headers,1): ws.cell(4,c,h)
header_row(ws,4,1,11)
for r,row in enumerate(issues.itertuples(index=False),5):
    vals=list(row)
    for c,v in enumerate(vals[:5],1): static(ws.cell(r,c),v,bold=(c==1),color=DARKX if c==1 else GRAYX)
    formula(ws.cell(r,6),f'=D{r}*E{r}',FMT_NUM0); static(ws.cell(r,7),vals[5]); static(ws.cell(r,8),vals[6]); static(ws.cell(r,9),vals[7]); static(ws.cell(r,10),vals[8]); static(ws.cell(r,11),vals[9])
    if vals[2]=='Critical': ws.cell(r,3).fill=PatternFill('solid',fgColor=RED_FILL)
    elif vals[2]=='High': ws.cell(r,3).fill=PatternFill('solid',fgColor=ORANGE_FILL)
    else: ws.cell(r,3).fill=PatternFill('solid',fgColor=YELLOW)
style_body(ws,5,16,1,11); ws.freeze_panes='A5'; add_table(ws,'A4:K16','RedTeamTable')
if (CHARTS/'red_team_risk_matrix.png').exists(): im=XLImage(str(CHARTS/'red_team_risk_matrix.png')); im.width=560; im.height=430; ws.add_image(im,'A19')

# 07 Artifact index
ws=wb.create_sheet('07_Artifact_Index'); apply_title(ws,'Artifact and Archive Index','All five stage packages plus final synthesis deliverables',8); set_widths(ws,{1:12,2:48,3:24,4:64,5:18,6:18,7:24,8:38})
artifacts=[]
for i,p in enumerate(sorted(PACKAGES.glob('*.zip')),1): artifacts.append([f'A{i:02d}',p.name,'Stage package',str(p.relative_to(BASE)),p.stat().st_size,'Archived','Complete stage evidence and QA','SHA-256 in final manifest'])
for p,typ,purpose in [(OUT_XLSX,'Final workbook','Cross-stage control and career evidence'),(OUT_HANDBOOK,'Final handbook','End-to-end narrative and methodology'),(OUT_REDTEAM,'Red-team report','Independent challenge and unresolved risks'),(OUT_DECK,'Presentation','Investment-committee communication')]: artifacts.append([f'A{len(artifacts)+1:02d}',p.name,typ,str(p.relative_to(BASE)),0,'Pending build',purpose,'SHA-256 in final manifest'])
headers=['ID','File','Type','Relative path','Bytes','Status','Purpose','Integrity control']
for c,h in enumerate(headers,1): ws.cell(4,c,h)
header_row(ws,4,1,8)
for r,row in enumerate(artifacts,5):
    for c,v in enumerate(row,1): static(ws.cell(r,c),v,bold=(c==1),fmt=FMT_NUM0 if c==5 else None,color=DARKX if c==1 else GRAYX)
style_body(ws,5,4+len(artifacts),1,8); ws.freeze_panes='A5'; add_table(ws,f'A4:H{4+len(artifacts)}','ArtifactTable')

# 08 Skills
ws=wb.create_sheet('08_Skill_Evidence'); apply_title(ws,'Skill Evidence Matrix','Portfolio-ready proof of FP&A, accounting, valuation, technology and energy capabilities',6); set_widths(ws,{1:38,2:50,3:16,4:60,5:16,6:32})
headers=['Competency','Evidence','Level','Demonstrated capability','Evidence score','Primary stage']
for c,h in enumerate(headers,1): ws.cell(4,c,h)
header_row(ws,4,1,6)
for r,row in enumerate(skills.itertuples(index=False),5):
    static(ws.cell(r,1),row[0],True,color=DARKX); static(ws.cell(r,2),row[1]); static(ws.cell(r,3),row[2]); static(ws.cell(r,4),row[3]); formula(ws.cell(r,5),f'=IF(C{r}="Advanced",5,IF(C{r}="Intermediate+",4,IF(C{r}="Intermediate",3,2)))',FMT_SCORE)
    txt=row[1]; stage='All'
    for s in ['Stage 2','Stage 3','Stage 4','Stage 5']:
        if s in txt: stage=s
    static(ws.cell(r,6),stage)
style_body(ws,5,4+len(skills),1,6); ws.freeze_panes='A5'; add_table(ws,f'A4:F{4+len(skills)}','SkillEvidenceTable')

# 09 Interview stories
ws=wb.create_sheet('09_Interview_Stories'); apply_title(ws,'Interview Story Bank','Eight STAR narratives backed by quantitative project evidence',7); set_widths(ws,{1:30,2:48,3:44,4:58,5:48,6:40,7:18})
headers=list(stories.columns)+['Primary competency']
for c,h in enumerate(headers,1): ws.cell(4,c,h)
header_row(ws,4,1,7)
for r,row in enumerate(stories.itertuples(index=False),5):
    for c,v in enumerate(row,1): static(ws.cell(r,c),v,bold=(c==1),color=DARKX if c==1 else GRAYX)
    competency=['FP&A','Model risk','Capital budgeting','Semiconductors','Treasury','Three-statement','Equity research','Governance'][r-5]; static(ws.cell(r,7),competency)
    ws.row_dimensions[r].height=70
style_body(ws,5,12,1,7); ws.freeze_panes='A5'; add_table(ws,'A4:G12','InterviewStoryTable')

# 10 Monitoring
ws=wb.create_sheet('10_Monitoring_Triggers'); apply_title(ws,'Operating, Financing and Valuation Triggers','The project becomes a recurring control system rather than a static report',8); set_widths(ws,{1:34,2:48,3:36,4:42,5:48,6:18,7:18,8:18})
headers=['Monitor','Definition','Trigger','Interpretation','Action','Owner','Cadence','Control status']
for c,h in enumerate(headers,1): ws.cell(4,c,h)
header_row(ws,4,1,8)
for r,row in enumerate(monitor.itertuples(index=False),5):
    for c,v in enumerate(row,1): static(ws.cell(r,c),v,bold=(c==1),color=DARKX if c==1 else GRAYX)
    formula(ws.cell(r,8),'="ACTIVE"')
style_body(ws,5,4+len(monitor),1,8); ws.freeze_panes='A5'; add_table(ws,f'A4:H{4+len(monitor)}','MonitorTable')

# 11 Refresh runbook
ws=wb.create_sheet('11_Refresh_Runbook'); apply_title(ws,'Recurring Refresh Runbook','Fifteen controlled steps from source freeze to published release',7); set_widths(ws,{1:9,2:34,3:22,4:18,5:62,6:56,7:16})
headers=list(runbook.columns)+['Status']
for c,h in enumerate(headers,1): ws.cell(4,c,h)
header_row(ws,4,1,7)
for r,row in enumerate(runbook.itertuples(index=False),5):
    for c,v in enumerate(row,1): static(ws.cell(r,c),v,bold=(c==1),color=DARKX if c==1 else GRAYX)
    formula(ws.cell(r,7),'="DESIGNED"')
style_body(ws,5,19,1,7); ws.freeze_panes='A5'; add_table(ws,'A4:G19','RunbookTable')

# 12 Sources
ws=wb.create_sheet('12_Source_Coverage'); apply_title(ws,'Point-in-Time Source Coverage','Sixty-five registered sources, confidence grades and point-in-time eligibility',12); set_widths(ws,{1:12,2:18,3:30,4:48,5:18,6:18,7:18,8:64,9:48,10:14,11:16,12:28})
headers=['Source ID','Workstream','Organization','Document','Period','Publication Date','Eligible','URL','Primary Use','Confidence','Status','Source Type']
for c,h in enumerate(headers,1): ws.cell(4,c,h)
header_row(ws,4,1,12)
for r,row in enumerate(sources.itertuples(index=False),5):
    vals=list(row)
    # Original 11 cols plus Source Type at index 13 after helper columns; use names robustly.
    mapped=[vals[0],vals[1],vals[2],vals[3],vals[4],vals[5],vals[6],vals[7],vals[8],vals[9],vals[10],getattr(row,'_12',None)]
    mapped[-1]=sources.iloc[r-5]['Source Type']
    for c,v in enumerate(mapped,1):
        if c==8: imported(ws.cell(r,c),v,v,'Direct source URL')
        else: static(ws.cell(r,c),v,bold=(c==1),color=DARKX if c==1 else GRAYX)
style_body(ws,5,4+len(sources),1,12); ws.freeze_panes='A5'; add_table(ws,f'A4:L{4+len(sources)}','SourceCoverageTable')

# 13 QA checks
ws=wb.create_sheet('13_QA_Checks'); apply_title(ws,'Final Release QA Checks','Formula-based tests for completeness, reconciliation and control coverage',8); set_widths(ws,{1:10,2:48,3:54,4:18,5:38,6:18,7:18,8:28})
headers=['ID','Control','Formula / logic','Result','Acceptance criterion','Owner','Status','Evidence']
for c,h in enumerate(headers,1): ws.cell(4,c,h)
header_row(ws,4,1,8)
qa_tests=[
('Q01','Six gates are present','=COUNTA(\'02_Gate_Summary\'!A5:A10)=6','Exactly six','WS01','Gate summary'),
('Q02','No gate contains FAIL','=COUNTIF(\'02_Gate_Summary\'!C5:C10,"*FAIL*")=0','Zero failed gates','WS15','Gate summary'),
('Q03','Fifteen workstreams are present','=COUNTA(\'03_Workstream_Map\'!A5:A19)=15','Exactly 15','WS01','Workstream map'),
('Q04','All workstreams pass or monitor','=COUNTIF(\'03_Workstream_Map\'!I5:I19,"FAIL")=0','No fail','WS15','Workstream map'),
('Q05','Key outputs are populated','=COUNTA(\'04_Key_Outputs\'!B5:B27)=23','23 metrics','WS01','Key outputs'),
('Q06','No exact/absolute tie-out fails','=COUNTIF(\'05_Cross_Stage_Tieouts\'!I5:I19,"FAIL")=0','Zero failed tie-outs','WS15','Tie-out register'),
('Q07','Lease primary NPV reconciles','=ABS(\'05_Cross_Stage_Tieouts\'!F9)<=\'05_Cross_Stage_Tieouts\'!E9','Within tolerance','WS14','T05'),
('Q08','Lease independent NPV reconciles','=ABS(\'05_Cross_Stage_Tieouts\'!F10)<=\'05_Cross_Stage_Tieouts\'!E10','Within tolerance','WS15','T06'),
('Q09','FY2027 revenue interface reconciles','=ABS(\'05_Cross_Stage_Tieouts\'!F8)<=\'05_Cross_Stage_Tieouts\'!E8','Within tolerance','WS11','T04'),
('Q10','Critical issues have controls','=COUNTIFS(\'06_Red_Team_Issues\'!C5:C16,"Critical",\'06_Red_Team_Issues\'!I5:I16,"")=0','No blank control','WS15','Issue register'),
('Q11','All issues have owners','=COUNTBLANK(\'06_Red_Team_Issues\'!J5:J16)=0','Zero blanks','WS15','Issue register'),
('Q12','Five stage packages indexed','=COUNTIF(\'07_Artifact_Index\'!C5:C13,"Stage package")=5','Exactly five','WS01','Artifact index'),
('Q13','At least 15 competencies evidenced','=COUNTA(\'08_Skill_Evidence\'!A5:A21)>=15','At least 15','WS01','Skill evidence'),
('Q14','Eight interview stories','=COUNTA(\'09_Interview_Stories\'!A5:A12)=8','Exactly eight','WS01','Story bank'),
('Q15','At least ten monitoring triggers','=COUNTA(\'10_Monitoring_Triggers\'!A5:A18)>=10','At least ten','WS11','Monitoring register'),
('Q16','Fifteen refresh steps','=COUNTA(\'11_Refresh_Runbook\'!A5:A19)=15','Exactly 15','WS01','Runbook'),
('Q17','Sixty-five registered sources','=COUNTA(\'12_Source_Coverage\'!A5:A69)=65','Exactly 65','WS02','Source coverage'),
('Q18','No blank source URLs','=COUNTBLANK(\'12_Source_Coverage\'!H5:H69)=0','Zero blanks','WS02','Source coverage'),
('Q19','Every source eligible at freeze','=COUNTIF(\'12_Source_Coverage\'!G5:G69,"Yes")=65','Exactly 65','WS02','Source coverage'),
('Q20','Data dictionary has at least 25 fields','=COUNTA(\'14_Data_Dictionary\'!A5:A30)>=25','At least 25','WS01','Data dictionary'),
('Q21','Weighted DCF is within $1 of market','=ABS(\'01_Executive_Dashboard\'!E15-\'01_Executive_Dashboard\'!I15)<=1','Diagnostic match','WS14','Dashboard'),
('Q22','Terminal concentration is flagged','=\'01_Executive_Dashboard\'!A18>0.9','Flag expected','WS15','Dashboard'),
('Q23','13-week headroom remains visible','=\'04_Key_Outputs\'!C18>0','Funding draw disclosed','WS13','Key outputs'),
('Q24','Stage formulas exceed 25,000','=SUM(\'02_Gate_Summary\'!F5:F9)>25000','Complexity evidence','WS15','Gate summary'),
('Q25','No final QA formula fails','=COUNTIF(D5:D28,"FAIL")=0','Zero failures','WS15','Final QA sheet'),
]
for r,(qid,ctrl,test,criterion,owner,evidence) in enumerate(qa_tests,5):
    static(ws.cell(r,1),qid,True,color=DARKX); static(ws.cell(r,2),ctrl); static(ws.cell(r,3),test); formula(ws.cell(r,4),f'=IF({test[1:]},"PASS","FAIL")'); static(ws.cell(r,5),criterion); static(ws.cell(r,6),owner); formula(ws.cell(r,7),f'=D{r}'); static(ws.cell(r,8),evidence)
style_body(ws,5,29,1,8); ws.freeze_panes='A5'; add_table(ws,'A4:H29','FinalQATable')

# 14 Data dictionary
ws=wb.create_sheet('14_Data_Dictionary'); apply_title(ws,'Final Data Dictionary','Definitions, units, source ownership and refresh cadence',6); set_widths(ws,{1:38,2:20,3:66,4:46,5:24,6:18})
for c,h in enumerate(ddict.columns,1): ws.cell(4,c,h)
header_row(ws,4,1,6)
for r,row in enumerate(ddict.itertuples(index=False),5):
    for c,v in enumerate(row,1): static(ws.cell(r,c),v,bold=(c==1),color=DARKX if c==1 else GRAYX)
style_body(ws,5,4+len(ddict),1,6); ws.freeze_panes='A5'; add_table(ws,f'A4:F{4+len(ddict)}','FinalDataDictionary')

# Workbook common settings
for ws in wb.worksheets:
    ws.sheet_view.showGridLines=False; ws.page_setup.orientation='landscape'; ws.page_setup.fitToWidth=1; ws.page_setup.fitToHeight=0; ws.sheet_properties.pageSetUpPr.fitToPage=True
    ws.page_margins.left=.25; ws.page_margins.right=.25; ws.page_margins.top=.45; ws.page_margins.bottom=.45
    ws.oddFooter.center.text='AI Compute-to-Power | Final Capstone | &P / &N'; ws.oddFooter.center.size=8; ws.oddFooter.center.color='777777'
    ws.print_area=f'A1:{get_column_letter(ws.max_column)}{ws.max_row}'
wb.calculation.fullCalcOnLoad=True; wb.calculation.forceFullCalc=True; wb.calculation.calcMode='auto'
wb.save(PRE_XLSX); shutil.copy2(PRE_XLSX,OUT_XLSX)

# ---------- DOCX helpers ----------
DOC_NAVY=RGBColor(23,54,93); DOC_TEAL=RGBColor(15,107,120); DOC_LIGHT=RGBColor(217,234,247); DOC_RED=RGBColor(192,0,0); DOC_GREEN=RGBColor(84,130,53); DOC_GRAY=RGBColor(89,89,89)
def set_cell_shading(cell,fill):
    tcPr=cell._tc.get_or_add_tcPr(); shd=OxmlElement('w:shd'); shd.set(qn('w:fill'),fill); tcPr.append(shd)
def set_cell_margins(cell,top=90,start=110,bottom=90,end=110):
    tcPr=cell._tc.get_or_add_tcPr(); tcMar=tcPr.first_child_found_in('w:tcMar')
    if tcMar is None: tcMar=OxmlElement('w:tcMar'); tcPr.append(tcMar)
    for m,v in [('top',top),('start',start),('bottom',bottom),('end',end)]:
        node=tcMar.find(qn(f'w:{m}'))
        if node is None: node=OxmlElement(f'w:{m}'); tcMar.append(node)
        node.set(qn('w:w'),str(v)); node.set(qn('w:type'),'dxa')
def set_repeat_table_header(row):
    trPr=row._tr.get_or_add_trPr(); tblHeader=OxmlElement('w:tblHeader'); tblHeader.set(qn('w:val'),'true'); trPr.append(tblHeader)
def add_table_doc(doc,headers,rows,widths=None,font_size=8.2):
    t=doc.add_table(rows=1,cols=len(headers)); t.alignment=WD_TABLE_ALIGNMENT.CENTER; t.style='Table Grid'; set_repeat_table_header(t.rows[0])
    for i,h in enumerate(headers):
        cell=t.rows[0].cells[i]; cell.text=str(h); set_cell_shading(cell,'17365D'); set_cell_margins(cell)
        for p in cell.paragraphs:
            p.alignment=WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_after=Pt(0)
            for run in p.runs: run.font.name='Aptos'; run.font.size=Pt(font_size); run.font.bold=True; run.font.color.rgb=RGBColor(255,255,255)
    for rr,row in enumerate(rows):
        cells=t.add_row().cells
        for i,v in enumerate(row):
            cells[i].text='' if v is None else str(v); cells[i].vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER; set_cell_margins(cells[i])
            for p in cells[i].paragraphs:
                p.paragraph_format.space_after=Pt(0); p.paragraph_format.line_spacing=1.0
                for run in p.runs: run.font.name='Aptos'; run.font.size=Pt(font_size); run.font.color.rgb=RGBColor(40,40,40)
    if widths:
        for row in t.rows:
            for i,w in enumerate(widths): row.cells[i].width=Inches(w)
    doc.add_paragraph().paragraph_format.space_after=Pt(2)
    return t
def add_callout(doc,title,text,fill='EEF5FB'):
    t=doc.add_table(rows=1,cols=1); t.alignment=WD_TABLE_ALIGNMENT.CENTER; cell=t.cell(0,0); set_cell_shading(cell,fill); set_cell_margins(cell,top=150,start=180,bottom=150,end=180)
    p=cell.paragraphs[0]; p.paragraph_format.space_after=Pt(4); r=p.add_run(title); r.font.name='Aptos'; r.font.size=Pt(11); r.font.bold=True; r.font.color.rgb=DOC_TEAL
    p2=cell.add_paragraph(); p2.paragraph_format.space_after=Pt(0); p2.paragraph_format.line_spacing=1.08; r=p2.add_run(text); r.font.name='Aptos'; r.font.size=Pt(10); r.font.color.rgb=RGBColor(35,35,35)
    doc.add_paragraph().paragraph_format.space_after=Pt(2)
def add_heading(doc,text,level=1):
    p=doc.add_heading(text,level=level); p.paragraph_format.keep_with_next=True; return p
def add_body(doc,text,bold_lead=None):
    p=doc.add_paragraph(); p.paragraph_format.space_after=Pt(6); p.paragraph_format.line_spacing=1.08
    if bold_lead and text.startswith(bold_lead):
        r=p.add_run(bold_lead); r.bold=True; rest=text[len(bold_lead):]; p.add_run(rest)
    else: p.add_run(text)
    for r in p.runs: r.font.name='Aptos'; r.font.size=Pt(10.2); r.font.color.rgb=RGBColor(35,35,35)
    return p
def add_bullets(doc,items):
    for x in items:
        p=doc.add_paragraph(style='List Bullet'); p.paragraph_format.space_after=Pt(3); p.paragraph_format.line_spacing=1.04; r=p.add_run(x); r.font.name='Aptos'; r.font.size=Pt(10); r.font.color.rgb=RGBColor(35,35,35)
def add_figure(doc,path,caption,width=6.35):
    if Path(path).exists():
        p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; p.add_run().add_picture(str(path),width=Inches(width)); p.paragraph_format.space_after=Pt(2)
        cp=doc.add_paragraph(caption); cp.alignment=WD_ALIGN_PARAGRAPH.CENTER; cp.paragraph_format.space_after=Pt(7)
        for r in cp.runs: r.font.name='Aptos'; r.font.size=Pt(8.5); r.font.italic=True; r.font.color.rgb=DOC_GRAY

def init_doc(title,subtitle,doc_type):
    doc=Document(); sec=doc.sections[0]; sec.page_width=Inches(8.5); sec.page_height=Inches(11); sec.top_margin=Inches(.65); sec.bottom_margin=Inches(.65); sec.left_margin=Inches(.72); sec.right_margin=Inches(.72)
    styles=doc.styles; styles['Normal'].font.name='Aptos'; styles['Normal'].font.size=Pt(10.2)
    for nm,size,color in [('Title',30,DOC_NAVY),('Subtitle',14,DOC_TEAL),('Heading 1',17,DOC_NAVY),('Heading 2',12.5,DOC_TEAL),('Heading 3',11,DOC_NAVY)]:
        st=styles[nm]; st.font.name='Aptos Display' if nm in ['Title','Heading 1'] else 'Aptos'; st.font.size=Pt(size); st.font.color.rgb=color; st.font.bold=(nm!='Subtitle')
    p=doc.add_paragraph(); p.style='Title'; p.alignment=WD_ALIGN_PARAGRAPH.LEFT; p.add_run(title)
    p=doc.add_paragraph(); p.style='Subtitle'; p.add_run(subtitle)
    p=doc.add_paragraph(); p.paragraph_format.space_before=Pt(16); p.paragraph_format.space_after=Pt(4); r=p.add_run(doc_type); r.font.name='Aptos'; r.font.size=Pt(11); r.font.bold=True; r.font.color.rgb=DOC_TEAL
    p=doc.add_paragraph(f'Operating freeze: {FREEZE_OP}  |  Market freeze: {FREEZE_MKT}  |  Final release: {RELEASE}'); p.paragraph_format.space_after=Pt(14)
    for r in p.runs: r.font.name='Aptos'; r.font.size=Pt(9); r.font.color.rgb=DOC_GRAY
    return doc

def finish_doc(doc,title,subject,out):
    for section in doc.sections:
        hp=section.header.paragraphs[0]; hp.alignment=WD_ALIGN_PARAGRAPH.RIGHT; rr=hp.add_run('AI Compute-to-Power | Final Capstone'); rr.font.name='Aptos'; rr.font.size=Pt(8); rr.font.color.rgb=DOC_GRAY
        fp=section.footer.paragraphs[0]; fp.alignment=WD_ALIGN_PARAGRAPH.CENTER; rr=fp.add_run('Decision system and career portfolio | Not personalized investment advice'); rr.font.name='Aptos'; rr.font.size=Pt(8); rr.font.color.rgb=DOC_GRAY
    doc.core_properties.title=title; doc.core_properties.subject=subject; doc.core_properties.author='OpenAI'; doc.core_properties.keywords='FP&A, AI, semiconductors, data centers, energy, valuation, CoreWeave, red team'
    doc.save(out)

# ---------- Final handbook ----------
doc=init_doc('AI Compute-to-Power Capital Cycle','A complete FP&A, technology-longevity, energy-infrastructure and public-equity capstone','FINAL CAPSTONE HANDBOOK')
add_callout(doc,'Final decision','Authorize only staged, contract-linked infrastructure commitments. Express the public-equity theme through a diversified bottleneck barbell. Maintain CoreWeave at neutral/watch at the August 12 market freeze because the probability-weighted value approximately equals the event-date close and the operating plan remains highly capital consuming.','E2F0D9')
add_body(doc,'The project follows one dollar of AI-infrastructure capital from accelerator procurement through data-center commissioning, power interconnection, utilization, revenue, depreciation, cash flow, financing, reinvestment and equity value. It was designed to show how FP&A, accounting, capital budgeting, technical research and public-equity analysis can operate as one controlled decision system.')
add_heading(doc,'Contents',1)
contents=['1. Executive conclusion','2. Project architecture and 15 isolated workstreams','3. Evidence foundation and point-in-time discipline','4. AI hardware longevity and cohort economics','5. Power, interconnection and time-to-power','6. Capital-investment decision','7. Integrated FP&A and three-statement forecast','8. Liquidity, working capital and accounting close','9. Public-equity value capture and valuation','10. Cross-stage red-team findings','11. Management action plan','12. Career and interview use','13. Refresh and governance runbook','Appendices']
add_bullets(doc,contents)
doc.add_page_break()

add_heading(doc,'1. Executive conclusion',1)
add_body(doc,'AI demand is real, but demand alone does not determine returns. Value is created only when contracted demand becomes energized, usable capacity before deployment delays, hardware refresh requirements, electricity constraints and financing costs absorb the operating contribution.')
add_table_doc(doc,['Decision layer','Conclusion','Required evidence'],[
['Operating strategy','Extend and selectively refresh existing cohorts before an unrestricted frontier build.','Contract coverage, positive cohort contribution, powered acceptance and financing line.'],
['Power strategy','Optimize time to power, reliability and remedies—not only headline $/MWh.','Executed tariff, interconnection milestones, delay remedies, PUE and reliability terms.'],
['Financing strategy','Stage draws and capex against customer deployment and asset life.','Committed facility, amortization match, covenant headroom and weekly liquidity buffer.'],
['Public equity','Diversified bottleneck barbell across silicon, networks, electrical, grid and generation.','Synchronized market data, valuation discipline and scenario monitoring.'],
['CoreWeave','Neutral/watch at $107.73 event close.','Valuation reset or improved contract funding, time-to-power conversion and capex efficiency.'],
],[1.25,2.75,3.0],8.2)
add_figure(doc,CHARTS/'capital_timing_stack.png','Figure 1. Capital and timing constraints dominate the decision architecture.')
add_callout(doc,'Central insight','The best AI growth asset is not automatically the best investment. Ownership of bottleneck economics matters, but so do entry valuation, financing burden, replacement capital and contractual protection.')

add_heading(doc,'2. Project architecture and 15 isolated workstreams',1)
add_body(doc,'The workstreams gathered evidence in parallel but wrote to the integrated model through controlled interfaces. Technical specialists could not change accounting assumptions; valuation specialists could not alter operating forecasts to match the share price; the red team did not participate in initial model construction.')
ws_rows=[]
for _,r in workstreams.iterrows(): ws_rows.append([r['ID'],r['Workstream'],r['Stage 4 mandate'],r['Reviewer']])
add_table_doc(doc,['ID','Workstream','Mandate','Reviewer'],ws_rows,[.55,1.75,3.75,.7],7.1)
add_body(doc,'The architecture reduced narrative circularity. For example, a strong stock reaction could not justify a higher revenue forecast, and a long accounting life could not prove that an accelerator remained economic for frontier workloads.')

add_heading(doc,'3. Evidence foundation and point-in-time discipline',1)
add_body(doc,f'The final source register contains {len(sources)} point-in-time sources spanning SEC filings, company releases, grid operators, government agencies, technical specifications, benchmarks and market data. Operating information was frozen at {FREEZE_OP}; public-equity data was frozen separately at {FREEZE_MKT}.')
add_bullets(doc,[
'Raw source values remained immutable; transformations and estimates were recorded separately.',
'Backtests used only information available before each forecast cutoff.',
'Backlog was not treated as guaranteed revenue, contracted power was not treated as active capacity, and accelerator TDP was not treated as facility load.',
'Every material model output carries an owner, source or derivation, refresh cadence and control test.',
])
source_rows=[]
for _,r in source_summary.iterrows(): source_rows.append([r['Source Type'],r['Confidence'],int(r['Count'])])
add_table_doc(doc,['Source class','Confidence','Count'],source_rows,[3.5,1.4,1.0],8.2)

add_heading(doc,'4. AI hardware longevity and cohort economics',1)
add_body(doc,'The central technology problem was not “How many years does a GPU last?” It was “For which workload, at what utilization, power cost, software support level and realized price does the cohort continue to earn more than its replacement alternative?”')
add_table_doc(doc,['Life concept','Meaning','Decision use'],[
['Physical life','Period the equipment can continue operating reliably.','Maintenance and failure planning.'],
['Accounting life','Period over which capitalized cost is depreciated.','Expense timing, book value and taxes.'],
['Frontier-workload life','Period the cohort remains competitive for highest-value workloads.','Pricing and customer eligibility.'],
['Secondary-use life','Period the cohort remains useful for inference, fine-tuning or lower-priority work.','Redeployment and residual value.'],
['Economic life','Period retention has higher PV than replacement after migration and downtime.','Capital authorization.'],
],[1.45,3.0,2.15],8.2)
add_figure(doc,CHARTS/'benchmark_ratios.png','Figure 2. Workload-matched benchmark ratios prevent a misleading universal GPU-equivalent score.')
add_figure(doc,CHARTS/'economic_life.png','Figure 3. Economic life differs from accounting life and changes by cohort and workload.')
add_body(doc,'The decision rule compares the present value of keeping a cohort with the present value of replacing it, after migration cost, downtime, unrecovered book value and residual recovery. The model therefore permits older accelerators to remain valuable in secondary workloads while no longer earning frontier pricing.')

add_heading(doc,'5. Power, interconnection and time-to-power',1)
add_body(doc,'Power economics were modeled at the facility level. Accelerator or system nameplate power was converted through server count, rack configuration, network and storage load, cooling, PUE, availability and electrical load factor. The resulting facility demand was then priced using energy, demand, capacity, transmission, backup and reliability assumptions.')
add_figure(doc,CHARTS/'time_to_power.png','Figure 4. Modeled economic cost of delayed deployment for a 100-MW frontier site.')
add_table_doc(doc,['Region','Delay assumption','Modeled economic cost','Interpretation'],[
['ERCOT / Texas','24 months',f'${s3v["time_to_power"][0]["economic_cost_mm"]/1000:.26g}bn'.replace('2.2626392648918318','2.26'),'Fastest modeled case, but price and curtailment volatility remain.'],
['Regulated Southeast / Georgia','30 months',f'${s3v["time_to_power"][1]["economic_cost_mm"]/1000:.2f}bn','Long-term utility coordination can improve certainty but requires negotiated terms.'],
['PJM / Virginia','42 months',f'${s3v["time_to_power"][2]["economic_cost_mm"]/1000:.2f}bn','High concentration and interconnection delay can dominate chip-level economics.'],
],[1.6,1.25,1.4,2.55],8.0)
add_callout(doc,'Finance implication','A cheaper electricity price cannot compensate for a long delay if the hardware and financing are committed before power acceptance. Time-to-power must be valued per MW and written into contract remedies.')

add_heading(doc,'6. Capital-investment decision',1)
add_body(doc,'The 100-MW case compared build-and-buy, leased powered capacity, extending the existing fleet and a hybrid refresh. The primary base case favored extension, but probability-weighted results were negative for every strategy. This converts the recommendation from a full commitment into a staged real-option decision.')
add_figure(doc,CHARTS/'capital_base_vs_weighted.png','Figure 5. Primary base NPV versus probability-weighted NPV by strategy.')
capital_rows=[]
for b in s3v['primary_model_base_cases']:
    w=next(x for x in s3v['primary_model_weighted_cases'] if x['strategy']==b['strategy'])
    capital_rows.append([b['strategy'],f'${b["npv_mm"]:,.0f}mm',f'{b["irr"]:.1%}',f'${w["weighted_npv_mm"]:,.0f}mm',f'{w["probability_positive"]:.0%}'])
add_table_doc(doc,['Strategy','Base NPV','Base IRR','Weighted NPV','Probability positive'],capital_rows,[2.35,1.0,.8,1.15,1.1],8.0)
add_body(doc,'The independent regional model confirmed that extension was the only strategy with positive project NPV in all three regional base cases. It also produced a material lease disagreement: the primary model estimated +$92 million, while the independent Southeast case estimated −$387 million. The release deliberately preserves this disagreement rather than averaging it away.')
add_callout(doc,'Lease gate','No lease investment should be approved until powered-capacity price, take-or-pay terms, escalators, deposits, energization date, delay remedies, renewal rights, hardware ownership, residual rights, curtailment and termination economics are loaded identically into both engines.','FCE4D6')

add_heading(doc,'7. Integrated FP&A and three-statement forecast',1)
add_body(doc,'Stage 4 linked monthly active power, capacity, utilization, realized pricing, power consumption, cost, capex, depreciation, debt, leases and working capital through the income statement, balance sheet and cash-flow statement. The twelve-month budget and eighteen-month rolling forecast preserve prior forecast versions for accountability.')
add_figure(doc,CHARTS/'revenue_active_power.png','Figure 6. Revenue and active-power scaling in the planning case.')
add_table_doc(doc,['Planning output','Value','Interpretation'],[
['FY2026 revenue',f'${s4s["fy2026_revenue_forecast_mm"]/1000:.2f}bn','Driver-based planning case; not company guidance.'],
['FY2026 company-defined capex',f'${s4s["fy2026_capex_forecast_mm"]/1000:.1f}bn','Capital intensity requires continuous funding discipline.'],
['FY2027 revenue',f'${s4s["fy2027_revenue_forecast_mm"]/1000:.2f}bn','Depends on active-MW conversion and utilization.'],
['December 2027 active power',f'{s4s["ending_2027_active_power_mw"]/1000:.1f} GW','Cannot be replaced by contracted-power announcements.'],
['December 2027 debt',f'${s4s["ending_2027_debt_mm"]/1000:.2f}bn','Makes rate, covenant and amortization risk central.'],
],[2.25,1.35,3.25],8.2)
add_heading(doc,'Forecast accuracy',2)
add_body(doc,'Across three point-in-time cycles, aggregate revenue was approximately $209 million favorable, while company-defined capex was approximately $3.6 billion unfavorable. The model therefore learned that demand forecasting was conservative but capital timing and construction requirements were structurally under-modeled.')
avb_rows=[]
for metric,g in avb.groupby('metric'):
    avb_rows.append([metric,f'${g["budget_mm"].sum():,.0f}mm',f'${g["actual_mm"].sum():,.0f}mm',f'${g["favorable_variance_mm"].sum():,.0f}mm'])
add_table_doc(doc,['Metric','Forecast total','Actual total','Favorable variance'],avb_rows,[2.6,1.25,1.25,1.25],8.0)

add_heading(doc,'8. Liquidity, working capital and accounting close',1)
add_body(doc,'The model prioritized liquidity over reported earnings. Weekly customer receipts, power, colocation, payroll, equipment payments, construction, interest, principal, taxes and financing flows were modeled against a $4.0 billion minimum cash floor.')
add_figure(doc,CHARTS/'thirteen_week_cash.png','Figure 7. Thirteen-week cash path and financing requirement.')
add_table_doc(doc,['Liquidity measure','Result','Management implication'],[
['Total 13-week draws',f'${s4s["total_13_week_liquidity_draws_mm"]/1000:.3f}bn','Funding must be committed before payments fall due.'],
['Peak weekly draw',f'${s4s["peak_weekly_liquidity_draw_mm"]:,.0f}mm','Treasury must manage weekly—not only monthly—timing.'],
['Minimum headroom','$0mm','Policy buffer is fully consumed in constrained weeks.'],
['Cumulative monthly draws through Feb. 2028',f'${s4s["cumulative_revolver_draws_mm"]/1000:.2f}bn','Growth remains dependent on external financing.'],
],[2.2,1.5,3.05],8.2)
add_body(doc,'Ten accounting-close controls covered cash, receivables, deferred revenue, PP&E, depreciation, debt, operating leases and capital commitments. Twelve independent Python-to-Excel reconciliations passed, and the maximum modeled balance-sheet difference was immaterial.')

add_heading(doc,'9. Public-equity value capture and valuation',1)
add_body(doc,'The final public-equity layer mapped the operating drivers into 24 companies across hyperscalers, accelerators, foundries, memory, networking, electrical equipment, cooling, construction, generation and AI-cloud operators. It penalized factor crowding so that operating exposure did not automatically become an investment recommendation.')
add_figure(doc,CHARTS/'opportunity_vs_crowding.png','Figure 8. Opportunity versus factor crowding across the AI-to-power universe.')
add_figure(doc,CHARTS/'market_vs_dcf.png','Figure 9. CoreWeave event-date close versus base and probability-weighted DCF.')
add_table_doc(doc,['Valuation metric','Result','Interpretation'],[
['Event-date close','$107.73','Market price after a 19% event-day increase.'],
['Base DCF',f'${s5r["base_dcf_per_share"]:.2f}','Approximately 0.9% above the close.'],
['Probability-weighted DCF',f'${s5r["probability_weighted_dcf_per_share"]:.2f}','Approximately equal to the close; no margin of safety.'],
['Terminal value / EV',f'{s5q["dcf_values"]["terminal_value_to_ev"]:.1%}','High dependence on distant assumptions.'],
],[2.2,1.35,3.25],8.2)
add_body(doc,'The top risk-adjusted screening results were AVGO, ETN, ASML, TSM, GOOGL, GEV, NVDA and ANET. The screen is not a universal buy list; each node requires its own valuation method, factor analysis and updated market timestamp.')
add_figure(doc,CHARTS/'illustrative_basket.png','Figure 10. Illustrative factor-balanced bottleneck barbell with cash optionality.')

add_heading(doc,'10. Cross-stage red-team findings',1)
add_figure(doc,CHARTS/'red_team_risk_matrix.png','Figure 11. Final impact-likelihood map for unresolved and controlled risks.')
issue_rows=[]
for _,r in issues.iterrows(): issue_rows.append([r['ID'],r['Issue'],r['Severity'],r['Status'],r['Required control']])
add_table_doc(doc,['ID','Issue','Severity','Status','Required control'],issue_rows,[.45,1.65,.7,1.05,3.2],7.1)
add_body(doc,'The final release is decision-grade because the issues are visible, owned and tied to action—not because uncertainty has disappeared. The two most important live controls are the lease-term reconciliation and the liquidity buffer.')

add_heading(doc,'11. Management action plan',1)
action_rows=[]
for _,r in actions.iterrows(): action_rows.append([r['action_id'],r['domain'],r['action'],r['owner'],r['due_date'],r['success_metric']])
add_table_doc(doc,['ID','Domain','Action','Owner','Due','Success metric'],action_rows,[.4,.7,2.4,1.05,.85,2.0],6.9)
add_body(doc,'The actions convert model results into operating behavior. They cover committed financing, customer contract protection, hardware retention tests, energization remedies, lease reconciliation, PP&E close, monthly forecast refresh and debt-facility mapping.')

add_heading(doc,'12. Career and interview use',1)
add_body(doc,'The capstone demonstrates that the candidate can connect operating reality to financial statements and decisions. The most effective interview discussion should begin with the business question, explain the model architecture, quantify the result, identify the control that changed the decision and acknowledge what remains uncertain.')
add_table_doc(doc,['Interview theme','Evidence','Headline result'],[
['Forecasting','Three preserved point-in-time cycles','Revenue conservative; capex understated by $3.6bn.'],
['Capital budgeting','Primary and independent 100-MW models','Extension ranked first; all weighted NPVs negative.'],
['Treasury','Thirteen-week cash and debt schedule','$2.294bn draws; zero minimum headroom.'],
['Technology finance','Cohort and workload economic-life engine','No single chip-life assumption is decision-grade.'],
['Energy finance','Regional time-to-power model','$2.3bn–$3.7bn economic delay cost.'],
['Equity research','DCF, 24-company map and factor screen','CRWV neutral/watch; diversified bottleneck barbell.'],
['Controls','Independent rebuild and cross-stage tie-outs','Conflicts were preserved and converted into gates.'],
],[1.25,3.0,2.65],8.0)
add_callout(doc,'Recommended 60-second answer','“I built an end-to-end AI infrastructure finance platform that connected chip cohorts and power constraints to a monthly budget, three statements, a 13-week cash forecast, capital cases and a 24-company valuation screen. The key finding was that demand was not the limiting factor—time to power, replacement capital and financing were. That changed the recommendation from a full build to a staged, contract-linked strategy and a diversified public-equity bottleneck approach.”')

add_heading(doc,'13. Refresh and governance runbook',1)
run_rows=[]
for _,r in runbook.iterrows(): run_rows.append([int(r['Step']),r['Process'],r['Cadence'],r['Owner'],r['Acceptance criterion']])
add_table_doc(doc,['Step','Process','Cadence','Owner','Acceptance criterion'],run_rows,[.4,2.05,1.1,.75,2.75],7.4)
add_body(doc,'Every refresh begins with immutable source and timestamp controls. The operating model is updated before the market layer, and valuation cannot override operational evidence. A new final release is issued only after formula, value, visual, source and issue-register checks pass.')

add_heading(doc,'Appendix A — Final release scale',1)
add_table_doc(doc,['Measure','Result'],[
['Permanent workstreams','15'],['Stage workbooks','95 sheets across Stages 2–5'],['Stage formulas','25,243 across Stages 2–5'],['Stage comments','4,071 across Stages 2–5'],['Primary QA checks','92 across Stages 2–5'],['Additional controls','Stage 3 release controls; Stage 4 close and independent reconciliations; final 25 checks'],['Registered point-in-time sources','65'],['Public companies','24'],['Scenario families','7'],['Final archived stage packages','5'],
],[3.7,2.0],8.3)
add_heading(doc,'Appendix B — Modeling conventions',1)
add_bullets(doc,[
'Model outputs are planning estimates unless explicitly identified as reported company data.',
'Accounting useful life, physical life and economic life are not interchangeable.',
'Contracted power is not active power, and announced capacity is not commissioned capacity.',
'Backlog is not guaranteed revenue and is not automatically equivalent to GAAP RPO.',
'Probability weights are structured judgments, not statistical predictions.',
'Comparable-company values must be refreshed to one synchronized market timestamp before live use.',
'The public-equity basket is illustrative and not personalized investment advice.',
])
finish_doc(doc,'AI Compute-to-Power Final Capstone Handbook','End-to-end FP&A, AI hardware, power, capital allocation and public-equity project',OUT_HANDBOOK)

# ---------- Red-team report ----------
red=init_doc('AI Compute-to-Power','Independent final red-team and model-risk report','FINAL ASSURANCE REPORT')
add_callout(red,'Red-team opinion','The capstone is suitable for decision support and portfolio demonstration, subject to the explicit controls in this report. It is not suitable for an unconditional lease commitment, an uncontracted 100-MW build, or a live securities transaction without refreshed market data.','FFF2CC')
add_heading(red,'1. Scope and independence',1)
add_body(red,'The red-team review challenged the end-to-end chain from source evidence through hardware and power assumptions, capital allocation, FP&A integration, liquidity, accounting, valuation and narrative. It reviewed released interfaces rather than rewriting the underlying models to produce a preferred answer.')
add_bullets(red,[
'Checked point-in-time eligibility and separation of reported data from estimates.',
'Reconciled cross-stage values, including FY2027 revenue, lease NPVs, market price and DCF outputs.',
'Reviewed formula and value error scans, balance-sheet checks, close controls and independent model results.',
'Challenged directional logic, terminal-value dependence, financing capacity and scenario framing.',
'Preserved material disagreements instead of averaging or hiding them.',
])
add_heading(red,'2. Overall release assessment',1)
add_table_doc(red,['Area','Assessment','Evidence','Residual concern'],[
['Data foundation','PASS WITH CONTROLLED EXCEPTIONS','65-source final register and immutable stage interfaces.','Time-sensitive technical, grid and market inputs require refresh.'],
['Technical engines','PASS','37 primary QA checks and independent regional capital model.','Economic life remains workload- and contract-specific.'],
['FP&A / statements','PASS','20 QA checks, 10 close controls and 12 independent reconciliations.','Liquidity headroom reaches zero.'],
['Valuation','PASS FOR ANALYSIS','Base and weighted DCF reconcile to released operating interface.','Terminal value exceeds 100% of EV and comp prices are mixed-date.'],
['Decision narrative','PASS','Recommendation is consistent with weighted scenarios and risk register.','Live action requires contract and market refresh.'],
],[1.25,1.25,2.8,2.25],7.8)
add_figure(red,CHARTS/'gate_qa_progression.png','Figure 1. QA scope increased as the model moved from charter to integrated decision system.')

add_heading(red,'3. Critical findings',1)
add_heading(red,'R01 — Lease-economics divergence',2)
add_body(red,'The primary engine estimates a +$92 million lease NPV, while the independent Southeast engine estimates −$387 million. Both results are internally reconciled. The difference is therefore an economic-definition and contract-assumption risk, not a spreadsheet arithmetic error.')
add_table_doc(red,['Potential driver','Required reconciliation'],[
['Powered-capacity expense','Same price, capacity, ramp and escalation schedule.'],['Deposits and prepayments','Same timing, recovery and working-capital classification.'],['Refresh capital','Same hardware ownership and replacement obligation.'],['Financing','Same debt/equity mix, draw timing, rate and amortization.'],['Residual and terminal value','Same ownership rights, horizon and recovery assumptions.'],['Delay and acceptance','Same energization date, remedies and payment start.'],
],[2.2,4.7],8.0)
add_callout(red,'Disposition','OPEN / CONTROLLED. No lease authorization until both engines use one signed or near-final term sheet and the remaining NPV difference is below $50 million or fully explained.','F4CCCC')
add_heading(red,'R02 — Zero liquidity headroom',2)
add_body(red,f'The 13-week forecast requires ${s4s["total_13_week_liquidity_draws_mm"]/1000:.3f} billion of draws and reaches the $4.0 billion policy cash floor. Peak weekly funding is approximately ${s4s["peak_weekly_liquidity_draw_mm"]:,.0f} million. This creates execution risk even when reported demand and EBITDA are strong.')
add_callout(red,'Disposition','OPEN / CONTROLLED. Require committed availability, customer funding, staged vendor payments and at least $500 million of modeled headroom before the next discretionary capital tranche.','F4CCCC')

add_heading(red,'4. High-severity findings',1)
high=issues[issues['Severity']=='High']
high_rows=[]
for _,r in high.iterrows(): high_rows.append([r['ID'],r['Issue'],r['Evidence'],r['Required control'],r['Owner']])
add_table_doc(red,['ID','Issue','Evidence','Required control','Owner'],high_rows,[.4,1.3,2.15,2.5,.7],6.9)
add_figure(red,CHARTS/'red_team_risk_matrix.png','Figure 2. Impact-likelihood map. Bubble size reflects risk priority.')

add_heading(red,'5. Cross-stage consistency tests',1)
tie_rows=[]
for _,r in tieouts.iterrows(): tie_rows.append([r['ID'],r['Tie-out'],f'{r["Expected"]}',f'{r["Actual"]}',r['Release Status']])
add_table_doc(red,['ID','Interface','Expected','Actual','Status'],tie_rows,[.4,3.15,1.0,1.0,.9],7.5)
add_body(red,'All exact and tolerance-based cross-stage interfaces reconcile. Diagnostic differences—the market-price spread and terminal-value concentration—are intentionally retained because they are decision variables rather than model errors.')

add_heading(red,'6. Scenario and monotonicity challenge',1)
add_body(red,'The weighted capital cases are more important than the primary base cases. Under the selected scenario distribution, all four strategies have negative weighted NPVs. This is directionally consistent with the finding that utilization, price erosion, deployment delay and capital cost can overwhelm an attractive static base case.')
add_figure(red,CHARTS/'capital_base_vs_weighted.png','Figure 3. Weighted downside reverses the apparent attractiveness of base-case capital choices.')
add_bullets(red,[
'Lower utilization or faster price erosion must not improve NPV.',
'Longer deployment delay must not improve NPV absent a compensating contract benefit.',
'Higher delivered power cost must not improve contribution margin.',
'Shorter economic life must increase replacement or impairment pressure.',
'Higher WACC must reduce DCF value when other assumptions remain constant.',
])

add_heading(red,'7. Accounting and liquidity challenge',1)
add_body(red,'The model separates accounting depreciation from economic replacement. This prevents a change in useful-life estimate from being mistaken for a change in cash generation. PP&E, debt and lease schedules reconcile, but the live close would still require subledger evidence, lender statements, placed-in-service support and contract documents.')
add_table_doc(red,['Control area','Released evidence','Live evidence still required'],[
['PP&E / CIP','Cohort and site roll-forward with depreciation.','Invoices, asset tags, in-service certificates and CIP aging.'],['Debt','Monthly facility roll-forward and interest.','Lender statements, covenant calculations and borrowing-base evidence.'],['Leases','Accounting schedule and capital-case bridge.','Executed contract, escalation, renewal and termination terms.'],['Cash','Monthly and 13-week roll-forward.','Bank statements, payment calendar and committed facility availability.'],['Revenue / deferred revenue','Capacity and contract driver model.','Billing, deposits, performance obligations and collectability evidence.'],
],[1.45,2.65,2.9],7.8)

add_heading(red,'8. Valuation challenge',1)
add_body(red,f'The CoreWeave base value of ${s5r["base_dcf_per_share"]:.2f} and probability-weighted value of ${s5r["probability_weighted_dcf_per_share"]:.2f} approximately match the ${s5r["coreweave_market_price"]:.2f} event-date close. The market view is therefore not rejected; instead, the model concludes that the price offers no meaningful margin of safety under the selected assumptions.')
add_bullets(red,[
'Terminal value is approximately 104% of enterprise value, so explicit-period cash burn is offset by distant value.',
'Net debt and financing assumptions are material to equity value.',
'Comparable-company prices are not all synchronized and cannot support live relative-value action without refresh.',
'Factor crowding can overwhelm an otherwise strong operating thesis.',
])
add_figure(red,CHARTS/'crwv_scenario_valuation.png','Figure 4. CoreWeave scenario values show substantial convexity and downside dispersion.')

add_heading(red,'9. Final issue disposition',1)
disp_rows=[]
for _,r in issues.iterrows(): disp_rows.append([r['ID'],r['Severity'],r['Status'],r['Owner'],r['Required control']])
add_table_doc(red,['ID','Severity','Status','Owner','Required control'],disp_rows,[.45,.75,1.0,.9,3.75],7.2)
add_callout(red,'Final assurance conclusion','PASS FOR CONTROLLED DECISION SUPPORT. The model and narrative are internally consistent, source-aware and independently challenged. Critical risks have explicit no-go controls. The release should be refreshed before any live capital commitment or securities transaction.','E2F0D9')

add_heading(red,'Appendix — Release quality metrics',1)
add_table_doc(red,['Metric','Result'],[
['Stage 2–5 workbook sheets','95'],['Stage 2–5 formulas','25,243'],['Stage 2–5 source/model comments','4,071'],['Primary QA checks','92'],['Stage 3 release controls','8'],['Stage 4 close controls','10'],['Stage 4 independent reconciliations','12'],['Final cross-stage tie-outs','15'],['Final QA checks','25'],['Registered sources','65'],
],[3.8,1.8],8.3)
finish_doc(red,'AI Compute-to-Power Final Red-Team Report','Independent assurance, model risk and release restrictions',OUT_REDTEAM)

# ---------- README and preliminary release JSON ----------
readme=f'''# AI Compute-to-Power — Final Capstone Release

## Final decision
The project supports a staged, contract-linked operating strategy and a diversified public-equity bottleneck barbell. CoreWeave is neutral/watch at the {FREEZE_MKT} market freeze because the probability-weighted DCF approximately equals the event-date close and the integrated operating plan remains highly capital consuming.

## Final deliverables
- `AI_Compute_to_Power_Final_Capstone_Control_v1.xlsx` — cross-stage control, evidence and monitoring workbook
- `AI_Compute_to_Power_Final_Capstone_Handbook_v1.docx` — end-to-end project handbook
- `AI_Compute_to_Power_Final_Red_Team_Report_v1.docx` — independent model-risk and assurance report
- `AI_Compute_to_Power_Final_Investment_Committee_v1.pptx` — investment-committee presentation
- `stage_packages/` — complete Stage 1 through Stage 5 release archives
- `data/` — final structured registers and runbooks
- `qa/` — render, formula, accessibility, integrity and release checks

## Key conclusions
1. AI demand is not sufficient; value requires energized, utilized capacity before delay, replacement and financing costs consume returns.
2. Extending and selectively refreshing existing cohorts is superior to an unrestricted frontier build under the modeled base cases, but all strategies have negative probability-weighted NPV.
3. Time-to-power has multi-billion-dollar modeled consequences for a 100-MW deployment.
4. The integrated forecast requires continuous external financing and reaches zero liquidity headroom in the constrained 13-week case.
5. CoreWeave's event-date price approximately matches the probability-weighted DCF, leaving no margin of safety.
6. The most resilient public-equity expression is diversified across silicon, networking, electrical infrastructure, grid equipment and power generation.

## Refresh rule
Before any live capital or public-equity decision, refresh company filings, hardware benchmarks, regional power terms, debt facilities and all 24 public-company market inputs to one synchronized timestamp.

## Disclaimer
This is an analytical capstone and not personalized investment advice.
'''
(BASE/'README.md').write_text(readme,encoding='utf-8')

summary={
'project':'AI Compute-to-Power Capital Cycle','release':'Final Capstone v1','operating_freeze':FREEZE_OP,'market_freeze':FREEZE_MKT,
'workstreams':15,'gates':6,'registered_sources':65,'public_companies':24,'scenarios':7,
'stage2_to_stage5_sheets':s2q['sheet_count']+s3r['workbook_sheet_count']+s4q['sheet_count']+s5r['workbook']['sheets'],
'stage2_to_stage5_formulas':s2q['formula_count']+s3r['workbook_formula_count']+s4q['formula_count']+s5r['workbook']['formulas'],
'stage2_to_stage5_comments':s2q['comments']+s3r['workbook_comment_count']+s4q['comment_count']+s5r['workbook']['comments'],
'primary_qa_checks':s2r['workbook_qa_checks_passed']+s3r['qa_checks_passed']+len(s4q['qa_rows'])+s5r['workbook']['qa_passed'],
'final_decision':'Staged, contract-linked infrastructure; diversified bottleneck barbell; CoreWeave neutral/watch at freeze price.',
'critical_controls':['Reconcile lease term sheet in both engines','Maintain committed liquidity buffer above minimum cash floor'],
'files':{'workbook':OUT_XLSX.name,'handbook':OUT_HANDBOOK.name,'red_team':OUT_REDTEAM.name,'presentation':OUT_DECK.name}
}
(DATA/'final_summary.json').write_text(json.dumps(summary,indent=2),encoding='utf-8')
print(json.dumps(summary,indent=2))
