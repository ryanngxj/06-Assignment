BILLWISE - AI INVOICE CAPTURE
==============================

BillWise is a beginner-friendly Streamlit app that reads invoice files and
extracts invoice header details and line items with the OpenAI Responses API.
It accepts JPEG, TIFF and PDF invoices and exports the extracted information
to an Excel workbook.

APP FOLDER
----------
C:\pythoncourse\apps\06-Assignment

IMPORTANT
---------
Use your existing Python 3.12 virtual environment named venv_py312.
Do not create a new virtual environment and do not put venv_py312 inside
the BillWise app folder.

INSTALLATION AND RUNNING
------------------------
1. Make sure your existing venv_py312 environment is switched on.
   Open Command Prompt and type exactly:

   activate

   Check that (venv_py312) appears at the beginning of the command prompt
   line. Do not install packages or run the app until you see it.

2. Save the downloaded billwise.zip file in this exact folder:

   C:\pythoncourse\apps\06-Assignment

3. Extract billwise.zip into this exact folder:

   C:\pythoncourse\apps\06-Assignment

   The files app.py, requirements.txt, .env and .gitignore should be directly
   inside C:\pythoncourse\apps\06-Assignment.

4. Open this exact folder in VS Code:

   C:\pythoncourse\apps\06-Assignment

5. In Command Prompt, change to the app folder:

   cd /d C:\pythoncourse\apps\06-Assignment

6. Install the required packages inside the already activated venv_py312:

   python -m pip install -r requirements.txt

7. Open the .env file in this app folder. Replace your_key_here with your
   OpenAI API key, keeping the same variable name and format:

   OPENAI_API_KEY=your_actual_api_key

   Save the file.

8. Run the app from the app folder:

   python -m streamlit run app.py

9. Streamlit will display a local web address. Open that address in your
   browser to use BillWise.

10. To stop the app, return to Command Prompt and press Ctrl + C.

API KEY SAFETY
--------------
Never upload, email, or share your real .env file or your OpenAI API key.
The .env file contains a secret. The .gitignore file is configured to ignore
.env, venv_py312/ and __pycache__/. The ZIP contains only a dummy .env file.

If the API key is missing or still says your_key_here, open .env, paste your
key, save the file, stop the app with Ctrl + C, and run the Streamlit command
again.

APP USAGE
---------
1. Choose a JPEG, TIFF or PDF invoice in the left column.
2. Click Submit Invoice.
3. Wait while BillWise extracts the invoice information.
4. Review the invoice details and line items in the right column.
5. Click Download to save the extracted data as an Excel workbook.
6. Click Reset / Upload New Invoice at the bottom to clear the current
   results and create a fresh upload control for another invoice.

MODEL AND FILE HANDLING
-----------------------
BillWise uses gpt-6-luna with the OpenAI Responses API. It is OpenAI's
efficient model for focused, high-volume tasks. PDF files are sent as PDF
file inputs. JPEG files are sent as image inputs. TIFF pages are converted
to PNG images in memory before being sent.

Invoice extraction is AI-assisted. Always review important values against
the original invoice before using them for payment or accounting.

ERROR HELP
----------
If an error occurs, expand the technical details section in the app and copy
the exact error message when asking for help. If OpenAI refuses a request,
BillWise shows a friendly message and the exact refusal text.
