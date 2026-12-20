SHIFT ACTIVITY AUTOMATION — BEGINNER SETUP
==========================================

WHAT THIS PROJECT DOES
- Lets you upload a photo of your mostly handwritten Daily Job Progress Sheet.
- Uses an AI vision model to read the page.
- Shows a preview so a human can correct uncertain handwriting.
- Saves approved activity rows and pending jobs into the Excel workbook.
- Shows a dashboard with totals and charts.
- Lets you download the updated Excel workbook.

IMPORTANT LIMIT
This is a working starter application, not a guarantee that handwriting will be read perfectly.
Always check the preview against the paper before saving. Do not use unverified extraction as an official maintenance record.
The AI reading step sends the uploaded image to the API provider configured with your API key. Follow your company's information-security rules.

PART 1 — INSTALL THE TOOLS (ONE TIME)
1. Use a Windows computer.
2. Install Python 3.11 or newer from https://www.python.org/downloads/
3. During Python installation, tick the box that says "Add Python to PATH".
4. Install a code editor such as Visual Studio Code (optional, but helpful).
5. Extract the ZIP file into a folder you can find easily, for example:
   Desktop\Shift_Activity_Automation_Project

PART 2 — OPEN THE PROJECT FOLDER
1. Open the extracted folder.
2. Click the folder address bar at the top of File Explorer.
3. Type cmd and press Enter. A black Command Prompt window opens in this folder.

PART 3 — INSTALL THE PROJECT'S SMALL TOOLS
Type each line below, then press Enter and wait for it to finish:

    py -m venv .venv
    .venv\Scripts\activate
    python -m pip install --upgrade pip
    pip install -r requirements.txt

If the command `py` is not recognised, Python may not have been installed correctly or added to PATH.

PART 4 — ADD YOUR AI API KEY
1. You need an API key from the AI provider account your organisation permits you to use.
2. API usage may cost money; check the provider's current pricing and your organisation's rules first.
3. Copy `.env.example` and name the copy `.env`.
4. Open `.env` in Notepad and replace `put_your_api_key_here` with your real API key. Never share the key or upload it to a public repository.
5. Save the file. The app automatically loads this `.env` file when it starts.
6. Optional: change OPENAI_MODEL to a vision-capable model available to your account.

You can also set the key in Command Prompt instead of using `.env`, but the `.env` method is easier for beginners.

PART 5 — START THE WEBSITE ON YOUR COMPUTER
In the same Command Prompt window, type:

    streamlit run app.py

Your browser should open the app. If it does not, copy the local URL shown in the Command Prompt (usually http://localhost:8501) into your browser.

PART 6 — USE IT
1. Choose the Upload & review tab.
2. Upload a sharp, upright photo with the full page visible.
3. Click Read this sheet with AI.
4. Review all extracted fields. Correct unclear words, equipment names, times and spares.
5. Tick the approval checkbox.
6. Click Save reviewed rows to Excel.
7. Open Dashboard to see the new totals and charts.
8. Use the Excel data tab to download the updated workbook.

WHERE IS THE EXCEL FILE?
The app updates `Shift_Activity_Automation_Starter.xlsx` in this same folder. The copy included in this project has blank activity tables so your first upload does not duplicate the demonstration rows from the earlier starter workbook.
Keep a backup copy before important use. If Excel has the workbook open, close it before saving from the app if Windows reports a file-lock error.

HOW TO STOP THE APP
Go back to the Command Prompt and press Ctrl+C.

COMMON PROBLEMS
- "OPENAI_API_KEY is not set": set the key in the same Command Prompt, then restart the app.
- "No module named streamlit": activate the environment and run `pip install -r requirements.txt`.
- AI output is wrong: improve the photo (upright, good light, close-up, no glare), then review/edit the preview.
- Excel file is locked: close the workbook in Excel and save again.
- Internet/API error: check internet, API account access, model access, and billing/usage settings.

WHAT IS NOT AUTOMATED YET
- Automatic duplicate-photo detection.
- Multi-page batch processing.
- Login/user roles and hosted website deployment.
- Plant-specific equipment-name dictionary and validation rules.
- Automatic opening of the workbook in desktop Excel.
These can be added after the first version works on your computer.


GEMINI SETUP (FREE TIER)
1. Install packages: python -m pip install -r requirements.txt
2. Make a copy of .env.example and rename the copy to .env (just .env, no .txt).
3. Open .env in Notepad and replace the example value with your Gemini API key. Do not share this file.
4. Save .env in the same folder as app.py.
5. Start the app: python -m streamlit run app.py
6. Open the local address shown in the terminal.

The app uses the Gemini API. Free-tier access and limits depend on Google's current account/project eligibility. Do not enable paid billing if you want to remain on the free tier.
