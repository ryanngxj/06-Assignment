import os
import base64
from io import BytesIO
from pathlib import Path

import streamlit as st
from dotenv import load_dotenv
from openai import OpenAI
from PIL import Image
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill


# Load the .env file from the same folder as this Python file.
load_dotenv(dotenv_path=Path(__file__).parent / ".env", override=True)

# Read the OpenAI API key and remove spaces and quote marks around it.
the_key = os.getenv("OPENAI_API_KEY")
if the_key is not None:
    the_key = the_key.strip().strip('"').strip("'").strip()

# Set the browser tab title and use the full page width.
st.set_page_config(
    page_title="BillWise - Invoice Capture",
    page_icon="🧾",
    layout="wide"
)

# Add the Ferrari red theme and simple page styling.
st.markdown(
    """
    <style>
    .stApp {
        background-color: #fffafa;
    }
    h1, h2, h3 {
        color: #c90024;
    }
    .billwise-header {
        background: linear-gradient(110deg, #a9001e, #ed1b35 58%, #c90024);
        color: white;
        padding: 30px 34px;
        border-radius: 16px;
        margin-bottom: 22px;
        box-shadow: 0 5px 16px rgba(169, 0, 30, 0.16);
    }
    .billwise-brand {
        display: flex;
        align-items: center;
        gap: 18px;
    }
    .billwise-logo-icon {
        width: 76px;
        height: 76px;
        flex-shrink: 0;
    }
    .billwise-header h1 {
        color: white;
        margin: 0;
        font-size: 54px;
        line-height: 1.05;
        font-weight: 800;
        letter-spacing: -1px;
    }
    .billwise-header p {
        color: #fff2f3;
        margin: 8px 0 0 2px;
        font-size: 19px;
        letter-spacing: 1.2px;
    }
    .billwise-reset {
        text-align: center;
        margin-top: 28px;
        padding-top: 16px;
        border-top: 1px solid #f2c4ca;
    }
    .billwise-reset-note {
        color: #75666a;
        font-size: 13px;
        margin-top: 5px;
    }
    @media (max-width: 700px) {
        .billwise-header {
            padding: 22px 18px;
        }
        .billwise-logo-icon {
            width: 54px;
            height: 54px;
        }
        .billwise-header h1 {
            font-size: 38px;
        }
        .billwise-header p {
            font-size: 14px;
        }
    }
    div.stButton > button {
        background-color: #c90024;
        color: white;
        border: 1px solid #c90024;
        border-radius: 8px;
        font-weight: bold;
    }
    div.stButton > button:hover {
        background-color: #a8001e;
        color: white;
        border: 1px solid #a8001e;
    }
    div.stDownloadButton > button {
        background-color: #c90024;
        color: white;
        border: 1px solid #c90024;
        border-radius: 8px;
        font-weight: bold;
    }
    .section-card {
        background: white;
        border: 1px solid #f1c4cb;
        border-left: 5px solid #c90024;
        border-radius: 10px;
        padding: 16px;
        margin-bottom: 12px;
    }
    </style>
    """,
    unsafe_allow_html=True
)

# Display the BillWise application heading.
st.markdown(
    """
    <div class="billwise-header">
        <div class="billwise-brand">
            <svg class="billwise-logo-icon" viewBox="0 0 100 100" role="img" aria-label="BillWise invoice logo">
                <path d="M24 9 H62 L80 27 V76 Q80 83 73 83 H24 Q17 83 17 76 V16 Q17 9 24 9 Z"
                      fill="none" stroke="#FFFFFF" stroke-width="6" stroke-linejoin="round"/>
                <path d="M61 10 V29 H79" fill="none" stroke="#FFFFFF" stroke-width="6" stroke-linejoin="round"/>
                <path d="M30 39 H58 M30 51 H58 M30 63 H49"
                      fill="none" stroke="#FFFFFF" stroke-width="5" stroke-linecap="round"/>
                <circle cx="72" cy="70" r="20" fill="#F6C343" stroke="#FFFFFF" stroke-width="4"/>
                <path d="M62 70 L69 77 L83 61"
                      fill="none" stroke="#A9001E" stroke-width="5" stroke-linecap="round" stroke-linejoin="round"/>
            </svg>
            <div>
                <h1>BillWise</h1>
                <p>AI-POWERED INVOICE CAPTURE</p>
            </div>
        </div>
    </div>
    """,
    unsafe_allow_html=True
)

# Keep the extracted invoice data when Streamlit refreshes the page.
if "invoice_details" not in st.session_state:
    st.session_state["invoice_details"] = None

if "invoice_line_items" not in st.session_state:
    st.session_state["invoice_line_items"] = []

if "invoice_file_name" not in st.session_state:
    st.session_state["invoice_file_name"] = ""

if "invoice_message" not in st.session_state:
    st.session_state["invoice_message"] = ""

if "uploader_version" not in st.session_state:
    st.session_state["uploader_version"] = 0


# Clear the previous invoice and create a fresh upload control.
def reset_billwise():
    st.session_state["invoice_details"] = None
    st.session_state["invoice_line_items"] = []
    st.session_state["invoice_file_name"] = ""
    st.session_state["invoice_message"] = ""
    st.session_state["uploader_version"] = st.session_state["uploader_version"] + 1

# Divide the page into an upload column and an extracted-data column.
upload_column, result_column = st.columns([1, 2], gap="large")

# Show the upload control and Submit Invoice button on the left.
with upload_column:
    st.subheader("1. Submit invoice")

    uploaded_invoice = st.file_uploader(
        "Choose an invoice",
        type=["jpg", "jpeg", "tif", "tiff", "pdf"],
        help="Accepted formats: JPEG, TIFF and PDF.",
        key="invoice_uploader_" + str(st.session_state["uploader_version"])
    )

    submit_invoice = st.button(
        "Submit Invoice",
        type="primary",
        use_container_width=True
    )

    st.caption("Supported formats: JPG, JPEG, TIF, TIFF and PDF.")

# Process the invoice only after the user clicks Submit Invoice.
if submit_invoice:
    st.session_state["invoice_details"] = None
    st.session_state["invoice_line_items"] = []
    st.session_state["invoice_message"] = ""

    if uploaded_invoice is None:
        st.warning("Please choose an invoice file before submitting.")
    elif the_key is None or the_key == "" or the_key.lower() == "your_key_here":
        st.error("Your OpenAI API key is missing.")
        st.info(
            "Open the .env file in this app folder, paste your OpenAI API key, "
            "save the file, and restart the app."
        )
        st.info("To restart, press Ctrl + C in Command Prompt, then run the app again.")
    else:
        # Create the OpenAI client using only the key loaded from .env.
        client = OpenAI(api_key=the_key)

        # Read the uploaded invoice file into memory.
        invoice_file_bytes = uploaded_invoice.getvalue()
        invoice_file_name = uploaded_invoice.name
        invoice_file_name_lower = invoice_file_name.lower()

        # Ask the model to extract the invoice fields in a simple labelled format.
        extraction_prompt = (
            "You are an invoice data extraction assistant. Read the attached invoice "
            "carefully and extract the information below. Do not guess or invent values. "
            "If a value is missing or unreadable, write Not found. Preserve the original "
            "currency and date as printed. Return plain text only, with one field per line. "
            "Use these exact labels and this exact order:\n"
            "INVOICE_NUMBER:\n"
            "INVOICE_DATE:\n"
            "DUE_DATE:\n"
            "SUPPLIER_NAME:\n"
            "SUPPLIER_ADDRESS:\n"
            "SUPPLIER_TAX_ID:\n"
            "BILL_TO_NAME:\n"
            "BILL_TO_ADDRESS:\n"
            "CUSTOMER_TAX_ID:\n"
            "PURCHASE_ORDER_NUMBER:\n"
            "CURRENCY:\n"
            "SUBTOTAL:\n"
            "TAX_AMOUNT:\n"
            "TOTAL_AMOUNT:\n"
            "PAYMENT_TERMS:\n"
            "Then add one line for every invoice line item using this exact format:\n"
            "LINE_ITEM: description || quantity || unit price || line total\n"
            "Do not include Markdown, code fences, explanations, or extra headings."
        )

        # Start the content list with the extraction instructions.
        message_content = []
        message_content.append(
            {
                "type": "input_text",
                "text": extraction_prompt
            }
        )

        # Prepare a PDF as a base64 file input for the Responses API.
        if invoice_file_name_lower.endswith(".pdf"):
            invoice_base64 = base64.b64encode(invoice_file_bytes).decode("utf-8")
            pdf_file_data = "data:application/pdf;base64," + invoice_base64

            message_content.append(
                {
                    "type": "input_file",
                    "filename": invoice_file_name,
                    "file_data": pdf_file_data,
                    "detail": "high"
                }
            )

        # Send a JPEG directly as a base64 image input.
        elif (
            invoice_file_name_lower.endswith(".jpg")
            or invoice_file_name_lower.endswith(".jpeg")
        ):
            invoice_base64 = base64.b64encode(invoice_file_bytes).decode("utf-8")
            jpeg_image_data = "data:image/jpeg;base64," + invoice_base64

            message_content.append(
                {
                    "type": "input_image",
                    "image_url": jpeg_image_data,
                    "detail": "high"
                }
            )

        # Convert every TIFF page to PNG because image inputs use supported web image formats.
        elif (
            invoice_file_name_lower.endswith(".tif")
            or invoice_file_name_lower.endswith(".tiff")
        ):
            tiff_image = Image.open(BytesIO(invoice_file_bytes))
            tiff_page_count = getattr(tiff_image, "n_frames", 1)
            tiff_page_number = 0

            for tiff_page_number in range(tiff_page_count):
                tiff_image.seek(tiff_page_number)
                tiff_page = tiff_image.convert("RGB")
                png_buffer = BytesIO()
                tiff_page.save(png_buffer, format="PNG")
                png_base64 = base64.b64encode(png_buffer.getvalue()).decode("utf-8")
                png_image_data = "data:image/png;base64," + png_base64

                message_content.append(
                    {
                        "type": "input_image",
                        "image_url": png_image_data,
                        "detail": "high"
                    }
                )

        # Show a progress message while OpenAI reads the invoice.
        with st.spinner("Reading invoice and extracting information..."):
            try:
                # Send the invoice and extraction instructions to the Responses API.
                response = client.responses.create(
                    model="gpt-6-luna",
                    reasoning={"effort": "none"},
                    max_output_tokens=5000,
                    input=[
                        {
                            "role": "user",
                            "content": message_content
                        }
                    ]
                )

                # Read the plain-text extraction returned by OpenAI.
                extracted_text = response.output_text

                # Check whether OpenAI returned a refusal message.
                refusal_text = ""
                for output_item in response.output:
                    if output_item.type == "message":
                        for content_item in output_item.content:
                            if content_item.type == "refusal":
                                refusal_text = content_item.refusal

                if refusal_text != "":
                    st.session_state["invoice_message"] = (
                        "OpenAI could not process this invoice request. "
                        "Please try another invoice or check the document."
                    )
                    st.error(st.session_state["invoice_message"])
                    with st.expander("Exact OpenAI refusal message"):
                        st.code(refusal_text)

                elif extracted_text.strip() == "":
                    st.session_state["invoice_message"] = (
                        "OpenAI did not return any extracted text. "
                        "Please try a clearer invoice file."
                    )
                    st.warning(st.session_state["invoice_message"])
                    with st.expander("Technical details"):
                        st.code("The Responses API returned an empty output_text value.")

                else:
                    # Prepare an empty dictionary for the invoice header fields.
                    invoice_details = {
                        "Invoice Number": "Not found",
                        "Invoice Date": "Not found",
                        "Due Date": "Not found",
                        "Supplier Name": "Not found",
                        "Supplier Address": "Not found",
                        "Supplier Tax ID": "Not found",
                        "Bill To Name": "Not found",
                        "Bill To Address": "Not found",
                        "Customer Tax ID": "Not found",
                        "Purchase Order Number": "Not found",
                        "Currency": "Not found",
                        "Subtotal": "Not found",
                        "Tax Amount": "Not found",
                        "Total Amount": "Not found",
                        "Payment Terms": "Not found"
                    }

                    # Prepare a list for the invoice line items.
                    invoice_line_items = []

                    # Match each output label to its friendly display name.
                    field_names = {
                        "INVOICE_NUMBER": "Invoice Number",
                        "INVOICE_DATE": "Invoice Date",
                        "DUE_DATE": "Due Date",
                        "SUPPLIER_NAME": "Supplier Name",
                        "SUPPLIER_ADDRESS": "Supplier Address",
                        "SUPPLIER_TAX_ID": "Supplier Tax ID",
                        "BILL_TO_NAME": "Bill To Name",
                        "BILL_TO_ADDRESS": "Bill To Address",
                        "CUSTOMER_TAX_ID": "Customer Tax ID",
                        "PURCHASE_ORDER_NUMBER": "Purchase Order Number",
                        "CURRENCY": "Currency",
                        "SUBTOTAL": "Subtotal",
                        "TAX_AMOUNT": "Tax Amount",
                        "TOTAL_AMOUNT": "Total Amount",
                        "PAYMENT_TERMS": "Payment Terms"
                    }

                    # Read the model answer one line at a time.
                    extracted_lines = extracted_text.splitlines()

                    for extracted_line in extracted_lines:
                        clean_line = extracted_line.strip()

                        if clean_line.startswith("```"):
                            continue

                        if clean_line.startswith("LINE_ITEM:"):
                            line_item_text = clean_line[len("LINE_ITEM:"):].strip()
                            line_item_parts = line_item_text.split("||")

                            if len(line_item_parts) >= 4:
                                line_item = {
                                    "Description": line_item_parts[0].strip(),
                                    "Quantity": line_item_parts[1].strip(),
                                    "Unit Price": line_item_parts[2].strip(),
                                    "Line Total": line_item_parts[3].strip()
                                }
                                invoice_line_items.append(line_item)

                        elif ":" in clean_line:
                            label_and_value = clean_line.split(":", 1)
                            extracted_label = label_and_value[0].strip()
                            extracted_value = label_and_value[1].strip()

                            if extracted_label in field_names:
                                display_name = field_names[extracted_label]
                                invoice_details[display_name] = extracted_value

                    # Save the extracted invoice data for display and Excel download.
                    st.session_state["invoice_details"] = invoice_details
                    st.session_state["invoice_line_items"] = invoice_line_items
                    st.session_state["invoice_file_name"] = invoice_file_name
                    st.session_state["invoice_message"] = "Invoice extraction completed."

            except Exception as api_error:
                # Show a friendly error and the exact technical message from the exception.
                st.error(
                    "BillWise could not extract this invoice. "
                    "Please check the file and your OpenAI API access."
                )
                with st.expander("Exact error message - copy this for help"):
                    st.code(str(api_error))

# Display the extracted invoice fields and line items on the right.
with result_column:
    st.subheader("2. Extracted invoice data")

    saved_invoice_details = st.session_state["invoice_details"]
    saved_invoice_line_items = st.session_state["invoice_line_items"]

    if saved_invoice_details is None:
        st.info("Submit an invoice to see the extracted information here.")
    else:
        # Show the extraction status and original invoice filename.
        st.success(st.session_state["invoice_message"])
        st.caption("Source file: " + st.session_state["invoice_file_name"])

        # Display the invoice header information as a readable table.
        st.markdown("### Invoice details")
        invoice_table_rows = []

        for field_name in saved_invoice_details:
            invoice_table_row = {
                "Field": field_name,
                "Extracted value": saved_invoice_details[field_name]
            }
            invoice_table_rows.append(invoice_table_row)

        st.dataframe(
            invoice_table_rows,
            use_container_width=True,
            hide_index=True
        )

        # Display the extracted line items in a separate table.
        st.markdown("### Invoice line items")

        if len(saved_invoice_line_items) > 0:
            st.dataframe(
                saved_invoice_line_items,
                use_container_width=True,
                hide_index=True
            )
        else:
            st.info("No invoice line items were returned.")

        try:
            # Create an Excel workbook with a sheet for invoice details.
            workbook = Workbook()
            details_sheet = workbook.active
            details_sheet.title = "Invoice Details"
            details_sheet.append(["Field", "Extracted Value"])

            for field_name in saved_invoice_details:
                details_sheet.append(
                    [field_name, saved_invoice_details[field_name]]
                )

            # Add a Ferrari-red header style to the invoice details sheet.
            for header_cell in details_sheet[1]:
                header_cell.font = Font(bold=True, color="FFFFFF")
                header_cell.fill = PatternFill(
                    fill_type="solid",
                    fgColor="C90024"
                )

            details_sheet.column_dimensions["A"].width = 28
            details_sheet.column_dimensions["B"].width = 55

            # Create a second Excel sheet for invoice line items.
            items_sheet = workbook.create_sheet("Line Items")
            items_sheet.append(
                ["Description", "Quantity", "Unit Price", "Line Total"]
            )

            for header_cell in items_sheet[1]:
                header_cell.font = Font(bold=True, color="FFFFFF")
                header_cell.fill = PatternFill(
                    fill_type="solid",
                    fgColor="C90024"
                )

            for line_item in saved_invoice_line_items:
                items_sheet.append(
                    [
                        line_item["Description"],
                        line_item["Quantity"],
                        line_item["Unit Price"],
                        line_item["Line Total"]
                    ]
                )

            items_sheet.column_dimensions["A"].width = 50
            items_sheet.column_dimensions["B"].width = 15
            items_sheet.column_dimensions["C"].width = 18
            items_sheet.column_dimensions["D"].width = 18

            # Save the workbook into memory instead of creating a local file.
            excel_buffer = BytesIO()
            workbook.save(excel_buffer)
            excel_file_bytes = excel_buffer.getvalue()

            # Display the Download button for the completed Excel workbook.
            st.download_button(
                label="Download",
                data=excel_file_bytes,
                file_name="BillWise_Invoice_Extraction.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )

        except Exception as excel_error:
            # Show the exact error if Excel preparation or download setup fails.
            st.error("BillWise could not prepare the Excel file.")
            with st.expander("Exact Excel error message"):
                st.code(str(excel_error))


# Show a reset button at the bottom so the user can upload another invoice.
st.markdown('<div class="billwise-reset">', unsafe_allow_html=True)
reset_column, reset_note_column = st.columns([1, 2])
with reset_column:
    st.button(
        "↻ Reset / Upload New Invoice",
        on_click=reset_billwise,
        use_container_width=True
    )
with reset_note_column:
    st.markdown(
        '<div class="billwise-reset-note">Clear the current results and start with a new invoice.</div>',
        unsafe_allow_html=True
    )
st.markdown("</div>", unsafe_allow_html=True)
