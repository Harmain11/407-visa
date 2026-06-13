import os
import json
import re
import time
import docx
import openai
import streamlit as st
from docx.shared import Pt
from pdf2docx import Converter

# ------------------ Custom Styling ------------------
st.markdown(
    """
    <style>
    /* Overall App Background */
    .stApp {
        background: linear-gradient(135deg, #ffecd2, #fcb69f);
        font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
    }
    /* Main Header Styling */
    h1 {
        background: linear-gradient(90deg, #ff7e5f, #feb47b);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
        text-align: center;
        padding: 10px;
        border-radius: 8px;
    }
    /* Additional Header Styling for h2 and h3 */
    h2, h3 {
        color: #333333;
    }
    /* Sidebar Styling */
    .css-1d391kg, .css-1d391kg:before {
        background: linear-gradient(135deg, #a1c4fd, #c2e9fb);
        border-radius: 10px;
        padding: 20px;
        font-size: 16px;
    }
    /* Sidebar Header Text Styling */
    .css-1d391kg h1, .css-1d391kg h2, .css-1d391kg h3 {
        color: #ffffff;
    }
    /* Button Styling */
    .stButton>button {
        background-color: #ff6f61;
        color: white;
        font-size: 18px;
        padding: 10px 24px;
        border: none;
        border-radius: 8px;
        box-shadow: 2px 2px 6px rgba(0,0,0,0.2);
    }
    /* Download Button Styling */
    .stDownloadButton>button {
        background-color: #6a82fb;
        color: white;
        font-size: 16px;
        padding: 8px 20px;
        border: none;
        border-radius: 8px;
        box-shadow: 2px 2px 6px rgba(0,0,0,0.2);
    }
    </style>
    """,
    unsafe_allow_html=True
)

# ------------------ Configuration ------------------

UPLOAD_FOLDER = "uploads"
CONVERTED_FOLDER = "converted"
OUTPUT_FOLDER = "output"
for folder in [UPLOAD_FOLDER, CONVERTED_FOLDER, OUTPUT_FOLDER]:
    os.makedirs(folder, exist_ok=True)

DOC_SETTINGS = {
    "Audit Plan": {
        "reference_doc": "Evidence of Training Locations and Employer (Training Program Agreement) - KIMMAYONG_ Kirk Jan.docx",
        "output_file": "personalized_407_audit_report.docx"
    },
    "Training Plan": {
        "reference_doc": "Evidence of Training Requirement (Training Plan) - KIMMAYONG_ Kirk Jan.docx",
        "output_file": "personalized_407_action_plan.docx"
    }
}

openai.api_key = "YOUR_OPENAI_API_KEY"

# ------------------ Updated Prompt Template ------------------
default_prompt_template = (
    "Below is a paragraph from a reference training plan document. Using the following user details, update the paragraph by "
    "inserting or replacing relevant text so that it becomes personalized. Also, ensure that any instance of 'Kimmayong Kirk' is replaced with the candidate's name provided. "
    "Keep the style, punctuation, and line breaks the same.\n\n"
    "User Details:\n{user_details}\n\n"
    "Reference Paragraph:\n{paragraph}\n\n"
    "Return only the updated paragraph text."
)

# ------------------ OpenAI Personalization Functions ------------------
def personalize_paragraph(paragraph_text, user_details, prompt_template=default_prompt_template):
    prompt = prompt_template.format(
        user_details=json.dumps(user_details, indent=2),
        paragraph=paragraph_text
    )
    response = openai.ChatCompletion.create(
        model="gpt-3.5-turbo",
        messages=[
            {"role": "system", "content": "You are an expert editor who personalizes text while preserving its original formatting."},
            {"role": "user", "content": prompt}
        ],
        temperature=0.7,
        max_tokens=500,
    )
    return response["choices"][0]["message"]["content"].strip()

def safe_personalize_paragraph(paragraph_text, user_details, prompt_template=default_prompt_template, retries=5, wait=0.7):
    for attempt in range(retries):
        try:
            return personalize_paragraph(paragraph_text, user_details, prompt_template)
        except openai.error.RateLimitError:
            st.warning(f"Rate limit reached, attempt {attempt+1}/{retries}. Waiting {wait} seconds...")
            time.sleep(wait)
    raise openai.error.RateLimitError("Rate limit reached after multiple retries.")

# ------------------ Helper Functions (Conversion & Extraction) ------------------
def convert_pdf_to_docx(pdf_path, docx_path):
    cv = Converter(pdf_path)
    cv.convert(docx_path, start=0, end=None)
    cv.close()
    st.info(f"Converted {pdf_path} to {docx_path}")

def extract_tables_from_docx(docx_path):
    document = docx.Document(docx_path)
    extracted_tables = []
    for idx, table in enumerate(document.tables):
        if len(table.rows) > 0 and len(table.rows[0].cells) > 0:
            topic = table.rows[0].cells[0].text.strip() or f"Table {idx+1}"
        else:
            topic = f"Table {idx+1}"
        if len(table.rows) >= 2:
            headers = [cell.text.strip() for cell in table.rows[0].cells]
            rows = []
            for row in table.rows[1:]:
                row_data = {}
                for header, cell in zip(headers, row.cells):
                    row_data[header] = cell.text.strip()
                rows.append(row_data)
        else:
            rows = [[cell.text.strip() for cell in row.cells] for row in table.rows]
        extracted_tables.append({
            "topic": topic,
            "answer": rows
        })
    return extracted_tables

def extract_candidate_info(json_data):
    for key, tables in json_data.items():
        for table in tables:
            answer = table.get("answer", [])
            for i, row in enumerate(answer):
                if isinstance(row, dict) and any("Name:" in str(v) for v in row.values()):
                    if i + 1 < len(answer):
                        candidate_row = answer[i + 1]
                        candidate_name = candidate_row.get("o", "").strip()
                        candidate_date = candidate_row.get("o  Demonstrates operational and", "").strip()
                        if candidate_name and candidate_date:
                            return candidate_name, candidate_date
    return "", ""

def get_bullet_prefix(text):
    stripped = text.lstrip()
    if stripped.startswith("o "):
        return "o "
    elif stripped.startswith("• "):
        return "• "
    return ""

def update_paragraph_text(para, new_text, original_text):
    if para.runs:
        first_run = para.runs[0]
        orig_font_name = first_run.font.name
        orig_font_size = first_run.font.size
    else:
        orig_font_name = None
        orig_font_size = None

    bullet_prefix = get_bullet_prefix(original_text)
    if bullet_prefix and not new_text.lstrip().startswith(bullet_prefix):
        new_text = bullet_prefix + new_text

    p_element = para._element
    for run in list(para.runs):
        p_element.remove(run._element)
    new_run = para.add_run(new_text)
    if orig_font_name is not None:
        new_run.font.name = orig_font_name
    if orig_font_size is not None:
        new_run.font.size = orig_font_size

def update_first_page_paragraph(para, candidate_name, candidate_date):
    if "Name:" in para.text:
        new_text = re.sub(r"(Name:\s*).+", r"\1" + candidate_name, para.text)
        update_paragraph_text(para, new_text, para.text)
    if "Date:" in para.text:
        new_text = re.sub(r"(Date:\s*).+", r"\1" + candidate_date, para.text)
        update_paragraph_text(para, new_text, para.text)

def force_font(doc, font_name="Calibri", font_size=Pt(11)):
    for para in doc.paragraphs:
        for run in para.runs:
            run.font.name = font_name
            run.font.size = Pt(font_size)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    for run in para.runs:
                        run.font.name = font_name
                        run.font.size = Pt(font_size)
    for section in doc.sections:
        for para in section.header.paragraphs:
            for run in para.runs:
                run.font.name = font_name
                run.font.size = Pt(font_size)
        for para in section.footer.paragraphs:
            for run in para.runs:
                run.font.name = font_name
                run.font.size = Pt(font_size)

def final_first_page_update(doc_path, candidate_name, candidate_date, cover_page_count=10):
    doc = docx.Document(doc_path)
    for i, para in enumerate(doc.paragraphs):
        if i < cover_page_count:
            update_first_page_paragraph(para, candidate_name, candidate_date)
    doc.save(doc_path)
    st.info(f"Final first page update complete for {doc_path}")

def process_doc(doc, user_details, candidate_name, candidate_date, prompt_template, cover_page_count=5):
    for i, para in enumerate(doc.paragraphs):
        if i < cover_page_count:
            update_first_page_paragraph(para, candidate_name, candidate_date)
        else:
            if para.text.strip():
                original_text = para.text
                try:
                    new_text = safe_personalize_paragraph(original_text, user_details, prompt_template=prompt_template)
                    if new_text and new_text != original_text:
                        update_paragraph_text(para, new_text, original_text)
                        st.write("Updated paragraph:")
                        st.write("Original:", original_text)
                        st.write("New:", new_text)
                except Exception as e:
                    st.error(f"Error processing paragraph: {e}")
    for section in doc.sections:
        for para in section.header.paragraphs:
            update_first_page_paragraph(para, candidate_name, candidate_date)
        for para in section.footer.paragraphs:
            update_first_page_paragraph(para, candidate_name, candidate_date)

# ------------------ New Function: Global Find-and-Replace ------------------
def replace_placeholder_text(doc, placeholder, replacement):
    """Replaces any occurrence of the placeholder text in the document with the replacement."""
    # Process body paragraphs.
    for para in doc.paragraphs:
        if placeholder in para.text:
            new_text = para.text.replace(placeholder, replacement)
            update_paragraph_text(para, new_text, para.text)
    # Process tables.
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    if placeholder in para.text:
                        new_text = para.text.replace(placeholder, replacement)
                        update_paragraph_text(para, new_text, para.text)
    # Process headers and footers.
    for section in doc.sections:
        for para in section.header.paragraphs:
            if placeholder in para.text:
                new_text = para.text.replace(placeholder, replacement)
                update_paragraph_text(para, new_text, para.text)
        for para in section.footer.paragraphs:
            if placeholder in para.text:
                new_text = para.text.replace(placeholder, replacement)
                update_paragraph_text(para, new_text, para.text)
    return doc

# ------------------ Streamlit App UI ------------------
st.title("Personalized 407 Visa Documents Generator")
st.write("Upload candidate detail PDFs to generate a personalized document. Choose the document type and customize the prompt and settings.")

st.sidebar.header("Customization Options")
doc_type = st.sidebar.selectbox("Select Document Type", list(DOC_SETTINGS.keys()))
custom_prompt = st.sidebar.text_area(
    "Instruction Prompt",
    value=default_prompt_template,
    help="Edit the base instruction prompt for text personalization."
)
additional_instructions = st.sidebar.text_area(
    "Additional Prompt Instructions",
    value="",
    help="Add any extra instructions to be appended to the base prompt."
)
cover_page_count = st.sidebar.number_input(
    "Cover Page Count (ignore personalization)",
    min_value=0,
    value=10,
    step=1,
    help="Number of initial pages (cover pages) to update only via regex."
)

st.sidebar.subheader("Force Font Settings")
force_font_checkbox = st.sidebar.checkbox("Force Font?", value=True)
font_family = st.sidebar.text_input("Font Family", value="Calibri")
font_size = st.sidebar.number_input("Font Size", min_value=6, max_value=72, value=11, step=1)

uploaded_files = st.file_uploader("Upload Candidate Details PDFs", type=["pdf"], accept_multiple_files=True)

if additional_instructions.strip():
    prompt_template = custom_prompt + "\nAdditional Instructions:\n" + additional_instructions
else:
    prompt_template = custom_prompt

if st.button("Generate Personalized Document"):
    if not uploaded_files:
        st.error("No candidate details PDFs uploaded. Please upload at least one PDF file.")
    else:
        with st.spinner("Processing documents..."):
            extracted_details = {}
            for uploaded_file in uploaded_files:
                filename = uploaded_file.name
                upload_path = os.path.join(UPLOAD_FOLDER, filename)
                with open(upload_path, "wb") as f:
                    f.write(uploaded_file.getbuffer())
                converted_filename = filename.rsplit(".", 1)[0] + ".docx"
                converted_path = os.path.join(CONVERTED_FOLDER, converted_filename)
                convert_pdf_to_docx(upload_path, converted_path)
                tables = extract_tables_from_docx(converted_path)
                extracted_details[filename] = tables

            json_path = os.path.join(OUTPUT_FOLDER, "extracted_tables.json")
            with open(json_path, "w", encoding="utf-8") as jf:
                json.dump(extracted_details, jf, indent=4)
            st.info("Extracted table data saved as extracted_tables.json.")

            candidate_name, candidate_date = extract_candidate_info(extracted_details)
            st.write(f"Candidate Name: {candidate_name}")
            st.write(f"Candidate Date: {candidate_date}")

            user_details = extracted_details

            reference_doc = DOC_SETTINGS[doc_type]["reference_doc"]
            output_filename = DOC_SETTINGS[doc_type]["output_file"]
            doc = docx.Document(reference_doc)

            process_doc(doc, user_details, candidate_name, candidate_date, prompt_template, cover_page_count=cover_page_count)
            
            if force_font_checkbox:
                force_font(doc, font_name=font_family, font_size=font_size)
            
            # NEW: Replace any lingering placeholder names.
            default_candidate_name = "Kimmayong Kirk"  # Adjust if necessary.
            doc = replace_placeholder_text(doc, default_candidate_name, candidate_name)

            output_path = os.path.join(OUTPUT_FOLDER, output_filename)
            doc.save(output_path)
            st.success(f"Personalization complete. DOCX saved as: {output_path}")

            final_first_page_update(output_path, candidate_name, candidate_date)

        with open(output_path, "rb") as f:
            st.download_button(
                label="Download Personalized Document",
                data=f,
                file_name=output_filename,
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            )
