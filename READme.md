# Streamlit Document Personalization App

## Overview
This Streamlit application provides a platform for document personalization using OpenAI's GPT-3.5. Users can upload, convert, extract, and personalize document content based on predefined templates. The application supports PDF-to-DOCX conversion, text extraction, and AI-based customization.

## Features
- **Document Uploading**: Users can upload documents for processing.
- **PDF to DOCX Conversion**: Converts uploaded PDFs into editable DOCX format.
- **Content Extraction**: Extracts tables and text from documents.
- **AI Personalization**: Uses OpenAI's GPT-3.5 to personalize document content.
- **Custom Styling**: Provides a visually appealing user interface.
- **Error Handling**: Ensures retries on API failures and user-friendly error messages.

## Installation
### Prerequisites
Ensure you have the following installed:
- Python 3.8+
- Pip

### Required Libraries
Install dependencies using pip:
```bash
pip install streamlit openai pdf2docx python-docx pandas
```

## Usage
### 1. Set Up OpenAI API Key
Replace the placeholder key in the script with your actual OpenAI API key:
```python
import openai
openai.api_key = "your-api-key-here"
```

### 2. Run the Application
Execute the following command to start the Streamlit app:
```bash
streamlit run app.py
```

### 3. Upload and Process Documents
- Upload a PDF or DOCX file.
- The application extracts text and tables.
- AI-powered personalization updates document content.
- Download the personalized document.

## Folder Structure
```
├── app.py                # Main Streamlit application script
├── uploads/              # Folder for storing uploaded files
├── converted/            # Folder for storing converted documents
├── output/               # Folder for storing final personalized documents
```

## Configuration
### Document Settings
Predefined document templates are stored in the `DOC_SETTINGS` dictionary:
```python
DOC_SETTINGS = {
    "Audit Plan": {
        "reference_doc": "Evidence of Training Locations and Employer.docx",
        "output_file": "personalized_audit_report.docx"
    },
    "Training Plan": {
        "reference_doc": "Evidence of Training Requirement.docx",
        "output_file": "personalized_action_plan.docx"
    }
}
```
Modify these settings to customize document references and output filenames.

## Error Handling
- The app retries API calls if a rate limit error occurs.
- Users receive warnings and error messages for invalid input.
- Validation ensures that uploaded files are in supported formats (PDF, DOCX).


