from io import BytesIO
import pandas as pd
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from processor import NAFION_117, NAFION_EFFICIENCY_SD

def make_word_report(meta,summary,figures,show_nafion_error=True):
    doc=Document()
    sec=doc.sections[0]
    sec.top_margin=Inches(.45); sec.bottom_margin=Inches(.45)
    sec.left_margin=Inches(.55); sec.right_margin=Inches(.55)
    doc.styles["Normal"].font.name="Arial"
    doc.styles["Normal"].font.size=Pt(9)
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    r=p.add_run(meta.get("experiment") or meta.get("title") or "VRFB Testing Summary")
    r.bold=True; r.font.size=Pt(14)
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    p.add_run(f"{meta.get('operator','')}  |  {meta.get('company','')}").italic=True
    p=doc.add_paragraph()
    p.add_run(f"Capacity Utilization (%): {meta.get('capacity_utilization_pct',0):.2f}").bold=True
    for idx,fig in enumerate(figures):
        if idx:
            doc.add_page_break()
        img=BytesIO()
        fig.savefig(img,format="png",dpi=220,bbox_inches="tight")
        img.seek(0)
        doc.add_picture(img,width=Inches(7.2))
    doc.add_page_break()
    doc.add_heading("Performance comparison summary",level=1)
    # Statistics for the uploaded sample and Nafion 117.
    

    stat_rows = []

# Exclude Cycle 1 from uploaded sample statistics
    uploaded_sample = summary[
        summary["Cycle"] > 1
    ].copy()

# Nafion reference retains all 15 cycles
    comparison_data = [
    ("Uploaded sample", uploaded_sample),
    ("Nafion 117", NAFION_117)
    ]

    for name, frame in comparison_data:

        row = {"Series": name}

        metrics = [
            ("EE (%)", "EE"),
            ("CE (%)", "CE"),
            ("VE (%)", "VE"),
            ("Discharging Capacity (Ah)", "Discharge capacity (Ah)")
        ]

        for col, short in metrics:

            if col in frame:

                values = pd.to_numeric(
                    frame[col],
                    errors="coerce"
                ).dropna()

                row[short + " AVG"] = (
                    float(values.mean())
                    if len(values) else 0.0
                )

                row[short + " SD"] = (
                    float(values.std(ddof=1))
                    if len(values) > 1 else 0.0
                )

        stat_rows.append(row)

    stat = pd.DataFrame(stat_rows)

    stat=pd.DataFrame(stat_rows)
    headers=list(stat.columns)
    table=doc.add_table(rows=1,cols=len(headers)); table.style="Table Grid"
    for cell,h in zip(table.rows[0].cells,headers): cell.text=h
    for _,row in stat.iterrows():
        cells=table.add_row().cells
        for cell,h in zip(cells,headers):
            val=row[h]
            cell.text=f"{val:.3f}" if isinstance(val,(int,float)) else str(val)
    doc.add_heading("Experimental details",level=1)
    details=[("Experiment code",meta.get("experiment")),("Sample code",meta.get("sample")), ("Date", meta.get("experiment_date")),
        ("Composition",meta.get("composition")),("Additives",meta.get("additives")),
        ("Curing",meta.get("curing")),("Thickness (µm)",meta.get("thickness")), ("Membrane weight (g)", meta.get("membrane_weight_g")),
        ("Doping condition", meta.get("doping_condition")),("Weight gain (%)", meta.get("weight_gain")), ("Thickness after doping (µm)", meta.get("thickness_after_doping_um")),
        ("Cell model",meta.get("cell")),("Electrolyte",meta.get("electrolyte")),
        ("Flow rate (mL/min)",meta.get("flow")),("Operating current (A)",meta.get("current")),
        ("Charge voltage limit (V)",meta.get("charge_limit")),
        ("Discharge voltage limit (V)",meta.get("discharge_limit")),
        ("Active area (cm²)",meta.get("active_area_cm2")),
        ("Electrolyte volume (mL)",meta.get("volume_ml")), ("Catholyte volume - post test (mL)", meta.get("catholyte_post_volume_ml")), ("Anolyte volume - post test (mL)", meta.get("anolyte_post_volume_ml")), ("Remarks",meta.get("remarks"))]
    t=doc.add_table(rows=0,cols=2); t.style="Table Grid"
    for key,val in details:
        if val not in (None,"",0,0.0):
            cells=t.add_row().cells; cells[0].text=str(key); cells[1].text=str(val)
    doc.add_heading("Cycle-wise processed results",level=1)
    cols=["Cycle","Discharging Capacity (Ah)","EE (%)","CE (%)","VE (%)"]
    t=doc.add_table(rows=1,cols=len(cols)); t.style="Table Grid"
    for cell,h in zip(t.rows[0].cells,cols): cell.text=h
    for _,row in summary.iterrows():
        cells=t.add_row().cells
        for cell,h in zip(cells,cols): cell.text=f"{row[h]:.3f}"
    out=BytesIO(); doc.save(out); out.seek(0); return out.getvalue()

def make_excel_report(meta,summary):
    wb=Workbook()
    ws=wb.active; ws.title="Uploaded Sample"
    ws.append(list(summary.columns))
    for row in summary.itertuples(index=False,name=None): ws.append(list(row))
    ref=wb.create_sheet("Nafion 117 Reference")
    ref.append(list(NAFION_117.columns))
    for row in NAFION_117.itertuples(index=False,name=None): ref.append(list(row))
    ws2=wb.create_sheet("Experimental Details")
    for key,val in meta.items(): ws2.append([key,str(val)])
    ws3 = wb.create_sheet("Reference SD")
    ws3.append(["Cycle", "EE SD (%)", "CE SD (%)", "VE SD (%)"])
    for i in range(15):
        ws3.append([
            i + 1,
            NAFION_EFFICIENCY_SD["EE (%)"][i],
            NAFION_EFFICIENCY_SD["CE (%)"][i],
            NAFION_EFFICIENCY_SD["VE (%)"][i],
        ])
    for sh in wb.worksheets:
        sh.freeze_panes="A2"
        for cell in sh[1]:
            cell.font=Font(bold=True,color="FFFFFF")
            cell.fill=PatternFill("solid",fgColor="244A64")
        for col in sh.columns:
            letter=col[0].column_letter
            sh.column_dimensions[letter].width=min(38,max(13,max(len(str(c.value or "")) for c in col)+2))
    out=BytesIO(); wb.save(out); out.seek(0); return out.getvalue()
