# Google Sheet Smart Loan Tracker & Amortization Engine

A powerful, custom-built Google Apps Script that instantly turns a blank Google Sheet into an automated loan management dashboard. It calculates complex non-linear repayment schedules based on construction disbursements and extra prepayments.

## 🚀 Key Features

*   **1-Click Dashboard Initialization:** Just run `initializeSetup()` and it generates the Config, Prepayments, Ledger, and Instructions tab.
*   **Intelligent Ledger Generation:** Computes compound interest dynamically, shifting balance caps automatically when the "final disbursement" trigger hits.
*   **Ad-hoc Principal Simulation:** Calculates massive interest savings dynamically based on extra out-of-pocket prepayments.
*   **Dynamic Visual Rendering:** Uses high-performance Google Sheets `setValues()` rendering grids rather than slow cell-by-cell loops.

## 💡 How to use (Installation)

1.  Open any Blank Google Sheet.
2.  Click `Extensions` > `Apps Script`.
3.  Erase all code in the script editor and copy-paste the contents of `Code.js`.
4.  Save the project.
5.  Close the script tab and refresh your Google Sheet.
6.  You will get a new menu right under the address bar `🏦 Smart Loan Tracker`. Click `Step 1: Init & Build Sheets`. 

## 👨‍💻 Author

**Rahul Raveendran**
