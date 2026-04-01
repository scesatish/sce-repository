import re
from io import BytesIO
from datetime import date

import streamlit as st
from docx import Document
from docx.shared import Inches

st.set_page_config(page_title="Buffalo SCE Research Portal", layout="wide")

BREED_OPTIONS = [
    "Murrah",
    "Surti",
    "Jaffarabadi",
    "Mehsana",
    "Nili-Ravi",
    "Pandharpuri",
    "Local/Non-descript",
    "Other",
]

DISCHARGE_OPTIONS = [
    "Absent",
    "Mucoid",
    "Mucopurulent",
    "Purulent",
    "Bloody",
]

TREATMENT_OPTIONS = [
    "Group I - Proteolytic Enzyme",
    "Group II - Cephalexin Antibiotic",
    "Group III - Healthy Control",
]


def safe_text(value) -> str:
    if value is None:
        return ""
    return str(value)


def safe_filename(text: str, fallback: str = "case_sheet") -> str:
    cleaned = re.sub(r"[^A-Za-z0-9_-]+", "_", safe_text(text).strip())
    cleaned = cleaned.strip("_")
    return cleaned or fallback


def calculate_pmn_pct(epithelial_cells: int, pmn_count: int) -> float:
    if epithelial_cells <= 0:
        return 0.0
    return round((pmn_count / epithelial_cells) * 100, 2)


def classify_sce(pmn_pct: float) -> str:
    return "Confirmed SCE" if pmn_pct >= 5.0 else "Non-SCE / Control"


def add_key_value_table(doc: Document, rows_data: list[tuple[str, str]]) -> None:
    table = doc.add_table(rows=len(rows_data), cols=2)
    table.style = "Table Grid"
    for i, (key, value) in enumerate(rows_data):
        table.cell(i, 0).text = safe_text(key)
        table.cell(i, 1).text = safe_text(value)


def generate_docx(data: dict, images: list) -> BytesIO:
    doc = Document()
    doc.add_heading("MASTER RESEARCH LOG: BUFFALO SCE STUDY (2025-26)", 0)

    doc.add_heading("I. FIELD IDENTITY & REPRODUCTIVE HISTORY", level=1)
    add_key_value_table(
        doc,
        [
            ("Case No", data["case_no"]),
            ("Date of Visit", data["visit_date"]),
            ("Farmer Name", data["farmer_name"]),
            ("Phone Number", data["phone_number"]),
            ("Village", data["village"]),
            ("Buffalo Tag No", data["tag_no"]),
            ("Breed", data["breed"]),
            ("Parity", data["parity"]),
            ("Body Condition Score (1-5)", data["bcs"]),
            ("Days Post-Partum", data["dpp"]),
            ("Vaginal Discharge", data["discharge"]),
        ],
    )

    doc.add_heading("II. SCREENING & TREATMENT", level=1)
    add_key_value_table(
        doc,
        [
            ("White Side Test", data["wst"]),
            ("Total Epithelial Cells", data["epithelial"]),
            ("Total PMNs", data["pmn_count"]),
            ("Calculated PMN%", f"{data['pmn_pct']}%"),
            ("SCE Status", data["sce_status"]),
            ("Treatment Group", data["treatment_group"]),
        ],
    )

    doc.add_heading("III. MOLECULAR METADATA", level=1)
    add_key_value_table(
        doc,
        [
            ("RBC Lysis Washings", data["rbc_washes"]),
            ("Storage Temperature", data["storage_temp"]),
            ("Notes", data["notes"] or "NA"),
        ],
    )

    doc.add_heading("IV. GENE EXPRESSION RESULTS (PLACEHOLDER)", level=1)
    doc.add_paragraph(
        "Target genes can be entered later: TNF-α, IL-1β, IFN-γ, TGF-β, IGF-1, TLR4, β-actin."
    )

    if images:
        doc.add_heading("V. RESEARCH PHOTOGRAPHS", level=1)
        for idx, img_file in enumerate(images, start=1):
            try:
                image_bytes = img_file.getvalue()
                if not image_bytes:
                    continue
                doc.add_paragraph(f"Image {idx}: {img_file.name}")
                doc.add_picture(BytesIO(image_bytes), width=Inches(4.8))
            except Exception:
                doc.add_paragraph(f"Image {idx}: {img_file.name} could not be inserted into the document.")

    output = BytesIO()
    doc.save(output)
    output.seek(0)
    return output


st.title("🐃 Buffalo Subclinical Endometritis Research Portal")
st.caption("Streamlit app for buffalo SCE thesis case recording and DOCX case-sheet generation")

with st.form("research_form"):
    col1, col2 = st.columns(2)

    with col1:
        st.subheader("Field Identity")
        case_no = st.text_input("Case No", placeholder="e.g., SCE-001")
        visit_date = st.date_input("Date of Visit", value=date.today())
        farmer_name = st.text_input("Farmer Name")
        phone_number = st.text_input("Phone Number")
        tag_no = st.text_input("Buffalo Tag No")
        village = st.text_input("Village")
        breed = st.selectbox("Breed", BREED_OPTIONS)
        parity = st.number_input("Parity", min_value=1, max_value=15, value=1, step=1)
        bcs = st.slider("BCS (1-5)", min_value=1.0, max_value=5.0, value=3.0, step=0.5)
        dpp = st.number_input("Days Post-Partum", min_value=0, max_value=400, value=30, step=1)
        discharge = st.radio("Vaginal Discharge", DISCHARGE_OPTIONS)

    with col2:
        st.subheader("Screening & Treatment")
        wst = st.text_area("White Side Test (colour/description)", placeholder="e.g., light yellow / moderate reaction")
        epithelial = st.number_input("Total Epithelial Cells", min_value=1, value=100, step=1)
        pmn_count = st.number_input("Total PMNs", min_value=0, value=0, step=1)
        pmn_pct = calculate_pmn_pct(int(epithelial), int(pmn_count))
        sce_status = classify_sce(pmn_pct)
        st.info(f"Calculated PMN%: {pmn_pct}%")
        st.write(f"**Interpretation:** {sce_status}")
        treatment_group = st.selectbox("Treatment Group", TREATMENT_OPTIONS)

    st.divider()
    st.subheader("Molecular Metadata")
    mcol1, mcol2 = st.columns(2)

    with mcol1:
        rbc_washes = st.number_input("RBC Lysis Washings Count", min_value=1, max_value=10, value=1, step=1)
        storage_temp = st.selectbox("Storage Temperature", ["-20°C", "-80°C", "Liquid Nitrogen"])
        notes = st.text_area("Additional Notes", placeholder="Optional case notes")

    with mcol2:
        uploaded_photos = st.file_uploader(
            "Upload Cytology / USG / Field Photos",
            accept_multiple_files=True,
            type=["png", "jpg", "jpeg"],
        )

    submitted = st.form_submit_button("Generate Case Sheet")

if submitted:
    if not case_no.strip():
        st.error("Please enter Case No.")
    elif not tag_no.strip():
        st.error("Please enter Buffalo Tag No.")
    else:
        data = {
            "case_no": case_no.strip(),
            "visit_date": visit_date.strftime("%d-%m-%Y"),
            "farmer_name": farmer_name.strip(),
            "phone_number": phone_number.strip(),
            "tag_no": tag_no.strip(),
            "village": village.strip(),
            "breed": breed,
            "parity": parity,
            "bcs": bcs,
            "dpp": dpp,
            "discharge": discharge,
            "wst": wst.strip(),
            "epithelial": epithelial,
            "pmn_count": pmn_count,
            "pmn_pct": pmn_pct,
            "sce_status": sce_status,
            "treatment_group": treatment_group,
            "rbc_washes": rbc_washes,
            "storage_temp": storage_temp,
            "notes": notes.strip(),
        }

        docx_file = generate_docx(data, uploaded_photos or [])
        st.success("Case sheet generated successfully.")

        download_name = f"Case_{safe_filename(case_no)}_{safe_filename(tag_no)}.docx"
        st.download_button(
            label="📥 Download Thesis Case Sheet (DOCX)",
            data=docx_file,
            file_name=download_name,
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )

st.divider()
st.markdown(
    """
### GitHub / Streamlit deployment notes
1. Save this file as `app.py`.
2. Save dependencies in `requirements.txt`.
3. Push both files to GitHub.
4. Deploy on Streamlit Community Cloud with `app.py` as the main file.
"""
)
