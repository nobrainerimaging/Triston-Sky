
# build_neurolife_v154_bundle.py
# Generates:
#   - NeuroLife_Toronto_v15_4_BUNDLED.xlsx
#   - NeuroLife_Toronto_v15_4_PowerPoint.pptx

import math, os
from datetime import datetime
import xlsxwriter
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
from pptx.chart.data import CategoryChartData, ChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION

COMPANY_NAME = "NeuroLife Centers Inc."
TAGLINE = "Live Longer, Think Sharper… It’s About the Brain."
PROJECT_SUBTITLE = "Saint Michael’s Pilot – Year-1 Financial Outlook"
FOOTER = "© NeuroLife Centers Inc. | Confidential – For Investor Use Only"
HOSPITAL_IMAGE_PATH = None  # set to a local image path if you want it in Slide 1

EXCEL_FILE = "NeuroLife_Toronto_v15_4_BUNDLED.xlsx"
PPTX_FILE  = "NeuroLife_Toronto_v15_4_PowerPoint.pptx"
USD_M_FORMAT = '$0.00,," M"'

def build_excel():
    wb = xlsxwriter.Workbook(EXCEL_FILE)
    fmt_header = wb.add_format({'bold': True, 'bg_color': '#E6EEF5', 'border':1})
    fmt_money  = wb.add_format({'num_format': '$#,##0', 'border':1})
    fmt_num    = wb.add_format({'num_format': '#,##0', 'border':1})
    fmt_pct    = wb.add_format({'num_format': '0.0%', 'border':1})
    fmt_text   = wb.add_format({'border':1})
    fmt_title  = wb.add_format({'bold': True, 'font_size': 12})
    fmt_usdM   = wb.add_format({'num_format': USD_M_FORMAT, 'border':1})

    # Assumptions
    s = wb.add_worksheet("Assumptions"); s.set_footer('&L' + FOOTER)
    data = [
        ("FX_USD", 0.73, 'pct'),
        ("Marketing_Pct", 0.20, 'pct'),
        ("Maintenance_CAD_per_year", 100000, 'money'),
        ("Depreciation_CAD_per_month", 1_000_000/60, 'money'),
        ("PET_Start_per_Month", 200, 'num'),
        ("PET_End_per_Month", 500, 'num'),
        ("PET_Ramp_Months", 6, 'num'),
        ("PET_Price", 3800, 'money'),
        ("PET_Radiopharm_Cost", 1500, 'money'),
        ("PET_Rent_per_Scan", 400, 'money'),
        ("PET_Reading_Fee", 100, 'money'),
        ("Infusion_New_Patients_per_Month", 100, 'num'),
        ("Infusion_Sessions_per_Patient_per_Month", 2, 'num'),
        ("Infusion_Price_per_Session", 1200, 'money'),
        ("Infusion_Drug_Cost_per_Session", 500, 'money'),
        ("Infusion_Facility_Rent_per_Month", 5000, 'money'),
        ("Infusion_Course_Months", 12, 'num'),
        ("Genetic_Test_Price", 200, 'money'),
        ("Blood_Test_Price", 300, 'money'),
        ("Genetic_Margin", 0.20, 'pct'),
        ("Blood_Test_COGS_per_Test", 75, 'money'),
        ("Blood_to_PET_Conversion", 0.30, 'pct'),
        ("Genetic_to_Blood_Conversion", 0.80, 'pct'),
        ("BB_Attendees_per_Month", 500, 'num'),
        ("BB_Sub_Conversion", 0.05, 'pct'),
        ("BB_OneTime_Conversion", 0.05, 'pct'),
        ("BB_Sub_Price_per_Month", 150, 'money'),
        ("BB_OneTime_Price", 50, 'money'),
        ("BB_Monthly_Churn", 0.10, 'pct'),
        ("BB_Gross_Margin", 0.50, 'pct'),
    ]
    s.write(0,0,"Key Assumptions (edit; model updates)", fmt_title)
    s.write(2,0,"Variable", fmt_header); s.write(2,1,"Value", fmt_header)
    start=3; refs={}
    for i,(k,v,t) in enumerate(data):
        s.write(start+i,0,k, fmt_text)
        if t=='pct':   s.write_number(start+i,1,v, fmt_pct)
        elif t=='money': s.write_number(start+i,1,v, fmt_money)
        else:          s.write_number(start+i,1,v, fmt_num)
        refs[k] = f"Assumptions!$B${start+i+1}"

    months = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"]

    # PET
    pet = wb.add_worksheet("PET Operations"); pet.set_footer('&L' + FOOTER)
    headers = ["Month","PET Scans","Revenue (C$)","Radiopharm Cost (C$)","St. Mike's Rent (C$)","Reading Fees (C$)","PET Gross Margin (C$)"]
    for c,h in enumerate(headers): pet.write(0,c,h, fmt_header)
    for i,m in enumerate(months, start=1):
        pet.write(i,0,m, fmt_text)
        pet.write_formula(i,1,
            f"=IF(ROW()-1<={refs['PET_Ramp_Months']},"
            f"ROUND({refs['PET_Start_per_Month']} + (ROW()-2)*({refs['PET_End_per_Month']}-{refs['PET_Start_per_Month']})/MAX({refs['PET_Ramp_Months']}-1,1),0),"
            f"{refs['PET_End_per_Month']})", fmt_num)
        pet.write_formula(i,2, f"=B{i+1}*{refs['PET_Price']}", fmt_money)
        pet.write_formula(i,3, f"=B{i+1}*{refs['PET_Radiopharm_Cost']}", fmt_money)
        pet.write_formula(i,4, f"=B{i+1}*{refs['PET_Rent_per_Scan']}", fmt_money)
        pet.write_formula(i,5, f"=B{i+1}*{refs['PET_Reading_Fee']}", fmt_money)
        pet.write_formula(i,6, f"=C{i+1}-(D{i+1}+E{i+1}+F{i+1})", fmt_money)
    pet.write(14,0,"Year 1 Total", fmt_header)
    for col in range(1,7):
        colL = xlsxwriter.utility.xl_col_to_name(col)
        fmt = fmt_num if col==1 else fmt_money
        pet.write_formula(14,col, f"=SUM({colL}2:{colL}13)", fmt)

    # Infusion
    inf = wb.add_worksheet("Infusion Cohorts"); inf.set_footer('&L'+FOOTER)
    headers = ["Month","New Infusion Patients","Active Infusion Patients","Infusion Sessions","Revenue (C$)","Drug Cost (C$)","Facility Rent (C$)"]
    for c,h in enumerate(headers): inf.write(0,c,h, fmt_header)
    for i,m in enumerate(months, start=1):
        inf.write(i,0,m, fmt_text)
        inf.write_formula(i,1, f"={refs['Infusion_New_Patients_per_Month']}", fmt_num)
        inf.write_formula(i,2, f"=MIN(ROW()-1,{refs['Infusion_Course_Months']})*{refs['Infusion_New_Patients_per_Month']}", fmt_num)
        inf.write_formula(i,3, f"=C{i+1}*{refs['Infusion_Sessions_per_Patient_per_Month']}", fmt_num)
        inf.write_formula(i,4, f"=D{i+1}*{refs['Infusion_Price_per_Session']}", fmt_money)
        inf.write_formula(i,5, f"=D{i+1}*{refs['Infusion_Drug_Cost_per_Session']}", fmt_money)
        inf.write_formula(i,6, f"={refs['Infusion_Facility_Rent_per_Month']}", fmt_money)
    inf.write(14,0,"Year 1 Total", fmt_header)
    for col in [3,4,5,6]:
        colL = xlsxwriter.utility.xl_col_to_name(col)
        inf.write_formula(14,col, f"=SUM({colL}2:{colL}13)", fmt_money if col!=3 else fmt_num)

    # Funnel & Tests
    tst = wb.add_worksheet("Funnel & Tests"); tst.set_footer('&L'+FOOTER)
    headers = ["Month","Genetic Tests","Blood Tests","Genetic Revenue (C$)","Blood Revenue (C$)","Total Testing Revenue (C$)","Genetic COGS (C$)","Blood COGS (C$)","Total Testing COGS (C$)","Testing Gross Profit (C$)"]
    for c,h in enumerate(headers): tst.write(0,c,h, fmt_header)
    for i,m in enumerate(months, start=1):
        tst.write(i,0,m, fmt_text)
        tst.write_formula(i,2, f"=ROUNDUP('PET Operations'!B{i+1}/{refs['Blood_to_PET_Conversion']},0)", fmt_num)
        tst.write_formula(i,1, f"=ROUNDUP(C{i+1}/{refs['Genetic_to_Blood_Conversion']},0)", fmt_num)
        tst.write_formula(i,3, f"=B{i+1}*{refs['Genetic_Test_Price']}", fmt_money)
        tst.write_formula(i,4, f"=C{i+1}*{refs['Blood_Test_Price']}", fmt_money)
        tst.write_formula(i,5, f"=D{i+1}+E{i+1}", fmt_money)
        tst.write_formula(i,6, f"=B{i+1}*{refs['Genetic_Test_Price']}*(1-{refs['Genetic_Margin']})", fmt_money)
        tst.write_formula(i,7, f"=C{i+1}*{refs['Blood_Test_COGS_per_Test']}", fmt_money)
        tst.write_formula(i,8, f"=G{i+1}+H{i+1}", fmt_money)
        tst.write_formula(i,9, f"=F{i+1}-I{i+1}", fmt_money)
    tst.write(14,0,"Year 1 Total", fmt_header)
    for col in [1,2,5,8,9]:
        colL = xlsxwriter.utility.xl_col_to_name(col)
        tst.write_formula(14,col, f"=SUM({colL}2:{colL}13)", fmt_money if col in (5,8,9) else fmt_num)

    # Brain Box
    bb = wb.add_worksheet("Brain Box Nutraceuticals"); bb.set_footer('&L'+FOOTER)
    headers = ["Month","Webinar Attendees","New Subscribers","One-Time Buyers","Active Subscribers","Cumulative Subscribers","Recurring Revenue (C$)","One-Time Revenue (C$)","Total Revenue (C$)","COGS (C$)","Gross Profit (C$)"]
    for c,h in enumerate(headers): bb.write(0,c,h, fmt_header)
    for i,m in enumerate(months, start=1):
        bb.write(i,0,m, fmt_text)
        bb.write_formula(i,1, f"={refs['BB_Attendees_per_Month']}", fmt_num)
        bb.write_formula(i,2, f"=B{i+1}*{refs['BB_Sub_Conversion']}", fmt_num)
        bb.write_formula(i,3, f"=B{i+1}*{refs['BB_OneTime_Conversion']}", fmt_num)
        if i==1:
            bb.write_formula(i,4, f"=C{i+1}", fmt_num)
            bb.write_formula(i,5, f"=C{i+1}", fmt_num)
        else:
            bb.write_formula(i,4, f"=E{i}*(1-{refs['BB_Monthly_Churn']})+C{i+1}", fmt_num)
            bb.write_formula(i,5, f"=F{i}+C{i+1}", fmt_num)
        bb.write_formula(i,6, f"=E{i+1}*{refs['BB_Sub_Price_per_Month']}", fmt_money)
        bb.write_formula(i,7, f"=D{i+1}*{refs['BB_OneTime_Price']}", fmt_money)
        bb.write_formula(i,8, f"=G{i+1}+H{i+1}", fmt_money)
        bb.write_formula(i,9, f"=I{i+1}*(1-{refs['BB_Gross_Margin']})", fmt_money)
        bb.write_formula(i,10, f"=I{i+1}-J{i+1}", fmt_money)
    bb.write(14,0,"Year 1 Total", fmt_header)
    for col in [8,9,10]:
        colL = xlsxwriter.utility.xl_col_to_name(col)
        bb.write_formula(14,col, f"=SUM({colL}2:{colL}13)", fmt_money)

    # Consolidated
    co = wb.add_worksheet("Consolidated"); co.set_footer('&L'+FOOTER)
    headers = ["Month","Revenue - PET (C$)","Revenue - Infusion (C$)","Revenue - Testing (C$)","Revenue - Nutraceuticals (C$)","Total Revenue (C$)",
               "COGS - PET (C$)","COGS - Infusion (C$)","COGS - Testing (C$)","COGS - Nutraceuticals (C$)","Total COGS (C$)",
               "Gross Profit (C$)","Marketing (20%) (C$)","Maintenance (C$)","Infusion Facility Rent (C$)","Depreciation (C$)",
               "Total Opex (C$)","EBITDA (C$)","EBIT (C$)","EBITDA Margin %"]
    for c,h in enumerate(headers): co.write(0,c,h, fmt_header)
    for i,m in enumerate(months, start=1):
        co.write(i,0,m, fmt_text)
        co.write_formula(i,1, f"='PET Operations'!C{i+1}", fmt_money)
        co.write_formula(i,2, f"='Infusion Cohorts'!E{i+1}", fmt_money)
        co.write_formula(i,3, f"='Funnel & Tests'!F{i+1}", fmt_money)
        co.write_formula(i,4, f"='Brain Box Nutraceuticals'!I{i+1}", fmt_money)
        co.write_formula(i,5, f"=SUM(B{i+1}:E{i+1})", fmt_money)
        co.write_formula(i,6, f"='PET Operations'!D{i+1}+'PET Operations'!E{i+1}+'PET Operations'!F{i+1}", fmt_money)
        co.write_formula(i,7, f"='Infusion Cohorts'!F{i+1}", fmt_money)
        co.write_formula(i,8, f"='Funnel & Tests'!I{i+1}", fmt_money)
        co.write_formula(i,9, f"='Brain Box Nutraceuticals'!J{i+1}", fmt_money)
        co.write_formula(i,10, f"=SUM(G{i+1}:J{i+1})", fmt_money)
        co.write_formula(i,11, f"=F{i+1}-K{i+1}", fmt_money)
        co.write_formula(i,12, f"=F{i+1}*{refs['Marketing_Pct']}", fmt_money)
        co.write_formula(i,13, f"={refs['Maintenance_CAD_per_year']}/12", fmt_money)
        co.write_formula(i,14, f"={refs['Infusion_Facility_Rent_per_Month']}", fmt_money)
        co.write_formula(i,15, f"={refs['Depreciation_CAD_per_month']}", fmt_money)
        co.write_formula(i,16, f"=SUM(M{i+1}:P{i+1})", fmt_money)
        co.write_formula(i,17, f"=L{i+1}-(Q{i+1}-P{i+1})", fmt_money)
        co.write_formula(i,18, f"=L{i+1}-Q{i+1}", fmt_money)
        co.write_formula(i,19, f"=IF(F{i+1}>0, R{i+1}/F{i+1}, \"\")", fmt_pct)
    co.write(14,0,"Year 1 Total", fmt_header)
    for col in [1,2,3,4,5,6,7,8,9,10,11,12,13,14,15,16,17,18]:
        colL = xlsxwriter.utility.xl_col_to_name(col)
        co.write_formula(14,col, f"=SUM({colL}2:{colL}13)", fmt_money)
    co.write_formula(14,19, f"=IF(F14>0, R14/F14, \"\")", fmt_pct)

    # Executive Summary (Year 1) — CAD / USD / %
    es = wb.add_worksheet("Executive Summary (Year 1)"); es.set_footer('&L'+FOOTER)
    es.write(0,0,"Executive Summary – Year 1", fmt_title)
    es.write(1,0,COMPANY_NAME); es.write(2,0,datetime.now().strftime("Generated: %Y-%m-%d %H:%M"))
    es.write(4,0,"Category", fmt_header); es.write(4,1,"CAD (C$)", fmt_header); es.write(4,2,"USD (@ FX)", fmt_header); es.write(4,3,"% of Revenue", fmt_header)

    row=5
    # volumes
    es.write(row,0,"Total PET Scans (count)"); es.write_formula(row,1,"='PET Operations'!B14", fmt_num); row+=1
    es.write(row,0,"Total Infusion Sessions (count)"); es.write_formula(row,1,"='Infusion Cohorts'!D14", fmt_num); row+=1
    es.write(row,0,"Total Genetic Tests (count)"); es.write_formula(row,1,"=SUM('Funnel & Tests'!B2:B13)", fmt_num); row+=1
    es.write(row,0,"Total Blood Tests (count)"); es.write_formula(row,1,"=SUM('Funnel & Tests'!C2:C13)", fmt_num); row+=1
    es.write(row,0,"Active Subscribers – Month 12 (count)"); es.write_formula(row,1,"='Brain Box Nutraceuticals'!E13", fmt_num); row+=2

    start_fin = row
    es.write(row,0,"PET Revenue"); es.write_formula(row,1,"='Consolidated'!B14", fmt_money); row+=1
    es.write(row,0,"Infusion Revenue"); es.write_formula(row,1,"='Consolidated'!C14", fmt_money); row+=1
    es.write(row,0,"Testing Revenue"); es.write_formula(row,1,"='Consolidated'!D14", fmt_money); row+=1
    es.write(row,0,"Nutraceutical Revenue"); es.write_formula(row,1,"='Consolidated'!E14", fmt_money); row+=1
    es.write(row,0,"Total Revenue"); es.write_formula(row,1,"='Consolidated'!F14", fmt_money); row_total = row; row+=1
    es.write(row,0,"Total COGS (All Segments)"); es.write_formula(row,1,"='Consolidated'!K14", fmt_money); row+=1
    es.write(row,0,"Gross Profit"); es.write_formula(row,1,"='Consolidated'!L14", fmt_money); row+=1
    es.write(row,0,"Marketing"); es.write_formula(row,1,"='Consolidated'!M14", fmt_money); row+=1
    es.write(row,0,"Other Opex (Maint + Rent + Deprec.)"); es.write_formula(row,1,"='Consolidated'!Q14-'Consolidated'!M14", fmt_money); row+=1
    es.write(row,0,"EBITDA"); es.write_formula(row,1,"='Consolidated'!R14", fmt_money); row+=1

    # USD & %
    for r in range(start_fin, row):
        es.write_formula(r,2, f"=B{r+1}*{refs['FX_USD']}", fmt_usdM)
    for r in range(start_fin, row):
        if r == row_total:
            es.write_formula(r,3,"=1", fmt_pct)
        else:
            es.write_formula(r,3, f"=IF($B${row_total+1}>0, B{r+1}/$B${row_total+1}, \"\")", fmt_pct)

    wb.close()

def build_powerpoint():
    prs = Presentation()
    width, height = prs.slide_width, prs.slide_height

    # Slide 1 - Title
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    rect = slide.shapes.add_shape(1, Inches(0), Inches(0), width, height)  # rectangle background
    rect.fill.solid(); rect.fill.fore_color.rgb = RGBColor(0x1F,0x4F,0x75)  # blue
    rect.line.fill.background()

    if HOSPITAL_IMAGE_PATH and os.path.exists(HOSPITAL_IMAGE_PATH):
        img = slide.shapes.add_picture(HOSPITAL_IMAGE_PATH, Inches(0), Inches(0), width=width, height=height)
        overlay = slide.shapes.add_shape(1, Inches(0), Inches(0), width, height)
        overlay.fill.solid(); overlay.fill.fore_color.rgb = RGBColor(0xB0,0xB8,0xC1); overlay.fill.fore_color.transparency = 0.65
        overlay.line.fill.background()
    else:
        overlay = slide.shapes.add_shape(1, width - Inches(5), height - Inches(3), Inches(5), Inches(3))
        overlay.fill.solid(); overlay.fill.fore_color.rgb = RGBColor(0xB0,0xB8,0xC1); overlay.fill.fore_color.transparency = 0.35
        overlay.line.fill.background()

    title = slide.shapes.add_textbox(Inches(0.6), Inches(0.6), width - Inches(1.2), Inches(1.2)).text_frame
    p = title.paragraphs[0]; p.text = COMPANY_NAME; p.font.size = Pt(22); p.font.bold = True; p.font.color.rgb = RGBColor(255,255,255)

    tag = slide.shapes.add_textbox(Inches(0.6), Inches(1.4), width - Inches(1.2), Inches(1.2)).text_frame
    t = tag.paragraphs[0]; t.text = f'"{TAGLINE}"'; t.font.size = Pt(28); t.font.bold=True; t.font.color.rgb = RGBColor(255,255,255)

    sub = slide.shapes.add_textbox(Inches(0.6), Inches(2.3), width - Inches(1.2), Inches(0.8)).text_frame
    s = sub.paragraphs[0]; s.text = PROJECT_SUBTITLE; s.font.size = Pt(18); s.font.color.rgb = RGBColor(255,255,255)

    foot = slide.shapes.add_textbox(Inches(0.6), height - Inches(0.6), width - Inches(1.2), Inches(0.4)).text_frame
    f = foot.paragraphs[0]; f.text = FOOTER; f.font.size = Pt(10); f.alignment = PP_ALIGN.LEFT; f.font.color.rgb = RGBColor(255,255,255)

    # Slide 2 - Year-1 Projections (recompute core totals locally to avoid Excel parsing)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    tbox = slide.shapes.add_textbox(Inches(0.6), Inches(0.4), width - Inches(1.2), Inches(0.7)).text_frame
    tp = tbox.paragraphs[0]; tp.text = "Year-1 Projections – Saint Michael’s Pilot"; tp.font.size = Pt(22); tp.font.bold = True

    # Defaults mirrored from Excel assumptions
    PET_Price=3800; PET_Scans=[200,260,320,380,440,500,500,500,500,500,500,500]
    Inf_new=100; Inf_sessions_per_pt=2; Inf_price=1200
    Genetic_price=200; Blood_price=300; Blood_to_PET=0.30; Genetic_to_Blood=0.80; FX=0.73

    pet_rev_y1 = sum([x*PET_Price for x in PET_Scans])
    active = [min(i+1,12)*Inf_new for i in range(12)]
    sessions = [a*Inf_sessions_per_pt for a in active]
    inf_rev_y1 = sum([s*Inf_price for s in sessions])
    blood_tests = [math.ceil(x/Blood_to_PET) for x in PET_Scans]
    genetic_tests= [math.ceil(b/Genetic_to_Blood) for b in blood_tests]
    tests_rev_y1 = sum([g*Genetic_price for g in genetic_tests]) + sum([b*Blood_price for b in blood_tests])
    attendees=500; sub_conv=0.05; one_conv=0.05; sub_price=150; one_price=50; churn=0.10; gm=0.50
    a=0; bb_rev_y1=0
    for i in range(12):
        new=int(round(attendees*sub_conv)); one=int(round(attendees*one_conv))
        a=a*(1-churn)+new
        bb_rev_y1 += a*sub_price + one*one_price
    seg_names=["PET","Infusion","Testing","Nutraceuticals"]
    seg_vals_cad=[pet_rev_y1, inf_rev_y1, tests_rev_y1, bb_rev_y1]; total=sum(seg_vals_cad); seg_vals_usd=[v*FX for v in seg_vals_cad]

    # Bar chart
    bar_data = CategoryChartData(); bar_data.categories = seg_names
    bar_data.add_series("CAD (C$)", seg_vals_cad); bar_data.add_series("USD (@0.73)", seg_vals_usd)
    bar = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.6), Inches(1.2), Inches(6.8), Inches(3.6), bar_data).chart
    bar.has_legend=True; bar.legend.position=XL_LEGEND_POSITION.BOTTOM

    # Pie chart
    pie_data = ChartData(); pie_data.categories=seg_names; pie_data.add_series("% of Revenue", seg_vals_cad)
    pie = slide.shapes.add_chart(XL_CHART_TYPE.PIE, Inches(7.6), Inches(1.2), Inches(5.0), Inches(3.6), pie_data).chart
    pie.has_legend=True; pie.legend.position=XL_LEGEND_POSITION.BOTTOM

    # Summary text
    txt = slide.shapes.add_textbox(Inches(0.6), Inches(5.1), Inches(12.0), Inches(1.2)).text_frame
    p1 = txt.paragraphs[0]; p1.text = f"Total Revenue:  C$ {total/1_000_000:,.2f} M  |  USD {total*FX/1_000_000:,.2f} M"; p1.font.size=Pt(16); p1.font.bold=True

    # EBITDA rough calc to display (kept consistent with earlier approach)
    PET_Rad=1500; PET_Rent=400; PET_Read=100; inf_drug=500; fx=FX
    pet_cogs = sum([x*(PET_Rad+PET_Rent+PET_Read) for x in PET_Scans])
    inf_cogs = sum([s*inf_drug for s in sessions])
    test_cogs= sum([math.ceil(b/Genetic_to_Blood)*160 for b in blood_tests]) + sum([b*75 for b in blood_tests])
    bb_cogs = bb_rev_y1*(1-0.50)
    gp = total-(pet_cogs+inf_cogs+test_cogs+bb_cogs)
    marketing = total*0.20; maint=100000/12; rent=5000; depr=1_000_000/60
    ebitda = gp - (marketing+maint+rent)  # add back depr
    p2 = txt.add_paragraph(); p2.text = f"EBITDA:        C$ {ebitda/1_000_000:,.2f} M  |  USD {ebitda*fx/1_000_000:,.2f} M   ({(ebitda/total)*100:,.1f}% margin)"
    p2.font.size=Pt(15); p2.font.bold=True

    prs.save(PPTX_FILE)

if __name__ == "__main__":
    build_excel()
    build_powerpoint()
    print(f"Generated files:\n - {EXCEL_FILE}\n - {PPTX_FILE}")
