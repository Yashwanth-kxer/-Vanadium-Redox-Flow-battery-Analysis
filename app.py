import streamlit as st
from processor import process_raw_file, build_comparison_figures, NAFION_117
from reports import make_word_report, make_excel_report

st.set_page_config(page_title="VRFB Comparison Report Builder", page_icon="⚡", layout="wide")
st.title("VRFB Battery Data & Comparison Report Builder")
st.caption("Upload one raw Arbin workbook. Nafion 117 is included automatically as the fixed reference series.")

with st.sidebar:
    st.header("1. Raw Arbin Data")
    raw_file = st.file_uploader(
        "Upload raw Arbin workbook",
        type=["xlsx"]
    )

    st.divider()

    st.header("2. Experimental Details")
    membrane_name = st.text_input(
        "Membrane name",
        placeholder="Example: PBI + 2% GO"
    )

    st.divider()
    st.subheader("Additional Experimental Details")

# 1. Experimental date
    experiment_date = st.date_input(
        "Date",
        value=None,
        help="Select the date of the VRFB experiment."
    )

# 2. Membrane weight
    membrane_weight = st.number_input(
        "Membrane weight (g)",
        min_value=0.0,
        value=0.0,
        step=0.01,
        format="%.3f"
    )

# 3. Doping condition
    doping_condition = st.text_input(
        "Doping condition",
        placeholder="Example: 2 M H2SO4, 24 hours"
    )

# 4. Weight gain
    weight_gain = st.number_input(
        "Weight gain (%)",
        min_value=0.0,
        value=0.0,
        step=0.1,
        format="%.2f"
    )

# 5. Thickness after doping
    thickness_after_doping = st.number_input(
        "Thickness after doping (µm)",
        min_value=0.0,
        value=0.0,
        step=0.1,
        format="%.2f"
    )

# 6. Catholyte volume after test
    catholyte_post_volume = st.number_input(
        "Catholyte volume - post test (mL)",
        min_value=0.0,
        value=0.0,
        step=1.0
    )

# 7. Anolyte volume after test
    anolyte_post_volume = st.number_input(
        "Anolyte volume - post test (mL)",
        min_value=0.0,
        value=0.0,
        step=1.0
    )

    experiment = st.text_input(
        "Experiment code",
        placeholder="Example: VRFB_Test"
    )
    sample = st.text_input(
        "Sample code",
        placeholder="Example: YA06FBMB1074"
    )
    composition = st.text_input(
        "Composition",
        placeholder="Example: PBI"
    )
    additives = st.text_input(
        "Additives",
        placeholder="Example: 2% GO"
    )
    curing = st.text_input("Curing conditions")
    thickness = st.number_input(
        "Membrane thickness (µm)",
        min_value=0.0,
        value=45.0
    )
    electrolyte = st.text_input("Electrolyte composition")
    volume = st.number_input(
        "Electrolyte volume (mL)",
        min_value=0.1,
        value=80.0
    )
    area = st.number_input(
        "Active area (cm²)",
        min_value=0.1,
        value=25.0
    )
    current = st.number_input(
        "Operating current (A)",
        min_value=0.0,
        value=3.75
    )
    flow = st.number_input(
        "Flow rate (mL/min)",
        min_value=0.0,
        value=90.0
    )
    charge_limit = st.number_input(
        "Charge voltage limit (V)",
        min_value=0.0,
        value=1.6
    )
    discharge_limit = st.number_input(
        "Discharge voltage limit (V)",
        min_value=0.0,
        value=0.9
    )
    show_na_error = st.checkbox(
        "Show Nafion 117 error bars",
        value=True
    )
    remarks = st.text_area("Experimental remarks")

if not raw_file:
    st.info("Upload the raw Arbin workbook to begin.")
    st.stop()

try:
    raw_bytes = raw_file.getvalue()
    with st.spinner("Processing raw Arbin data…"):
        result = process_raw_file(
            raw_bytes,
            electrolyte_volume_ml=volume
        )
except Exception as exc:
    st.error(f"Could not process this workbook: {exc}")
    st.stop()

# Fallback label if membrane name is left blank
display_name = membrane_name.strip() or "Uploaded sample"

meta = {
    "title": experiment or "VRFB Testing Summary",
    "experiment": experiment,
    "sample": sample,
    "membrane_name": display_name,
    "composition": composition,
    "additives": additives,
    "curing": curing,

    "experiment_date": (
        experiment_date.strftime("%d-%m-%Y")
        if experiment_date else ""
    ),
    "thickness": thickness,
    "membrane_weight_g": membrane_weight,

    "doping_condition": doping_condition,

    "weight_gain": weight_gain,

    "thickness_after_doping_um": thickness_after_doping,

    "catholyte_post_volume_ml": catholyte_post_volume,

    "anolyte_post_volume_ml": anolyte_post_volume,


    "electrolyte": electrolyte,
    "volume_ml": volume,
    "active_area_cm2": area,
    "current": current,
    "flow": flow,
    "charge_limit": charge_limit,
    "discharge_limit": discharge_limit,
    "remarks": remarks
}

st.success(f"Processed {len(result['summary'])} cycles from `{result['source_sheet']}`.")
with st.expander("Detected processing details", expanded=True):
    st.write(f"Charge step(s): **{result['charge_steps']}** · Discharge step(s): **{result['discharge_steps']}**")
    st.caption("Charge/discharge direction is detected from the sign of measured current. Verify the polarity convention for your Arbin channel.")

st.header("1. Default comparison reference: Nafion 117")
st.write("Nafion 117 values transcribed from the reference tables supplied. These are automatically included in all four comparison graphs.")
with st.expander("View embedded Nafion 117 reference data"):
    st.dataframe(NAFION_117, width="stretch", hide_index=True)

st.header("2. Comparison graph preview")
figures = build_comparison_figures(
    result["summary"],
    show_nafion_error=show_na_error,
    sample_name=display_name
)
for fig in figures:
    st.pyplot(fig, width="stretch")

st.header("3. Processed cycle data")
st.dataframe(result["summary"], width="stretch", hide_index=True)

st.header("4. Generate reports")
left, right = st.columns(2)
with left:
    if st.button("Generate Word report (.docx)", type="primary"):
        docx_bytes = make_word_report(meta, result["summary"], figures, show_nafion_error=show_na_error)
        st.download_button(
            "Download Word report",
            docx_bytes,
            file_name=f"{experiment or 'VRFB'}_Comparison_Report.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )
with right:
    if st.button("Generate Excel report (.xlsx)"):
        xlsx_bytes = make_excel_report(meta, result["summary"])
        st.download_button(
            "Download Excel report",
            xlsx_bytes,
            file_name=f"{experiment or 'VRFB'}_Processed_Data.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

st.caption("Nafion 117 is a fixed reference series. Uploaded-sample error bars are not fabricated: the raw file is one measured series. Add replicate measurements if sample standard-deviation error bars are required.")