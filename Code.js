/**
 * 🏦 Construction Linked Loan Payment Plan Tracker
 * Custom Amortization & Tranche Engine for Google Sheets
 * Created by: Rahul Raveendran
 */

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('🏦 Smart Loan Tracker')
      .addItem('Step 1: Init & Build Sheets', 'initializeSetup')
      .addSeparator()
      .addItem('▶️ Generate Auto-Schedule', 'generateSchedule')
      .addToUi();
}

function initializeSetup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // ==========================================
  // 0. Instructions Sheet
  let instructionsSheet = ss.getSheetByName('Instructions');
  if(!instructionsSheet) {
    instructionsSheet = ss.insertSheet('Instructions', 0);
  } else {
    instructionsSheet.clear();
  }
  
  instructionsSheet.getRange("A1").setValue("Construction Linked Loan Payment Plan Tracker");
  instructionsSheet.getRange("A2").setValue("Created by: Rahul Raveendran");
  
  instructionsSheet.getRange("A1:D1").merge().setFontSize(18).setFontWeight("bold").setFontColor("#1a73e8");
  instructionsSheet.getRange("A2:D2").merge().setFontSize(12).setFontStyle("italic").setFontColor("#5f6368");
  
  const instructions = [
    ["", "", ""],
    ["📌 Setup Instructions & Guide", "", ""],
    ["", "", ""],
    ["1. Configuring Your Loan", "Go to the 'Config' tab to enter your total loan amount, interest rate, duration, and start date.", ""],
    ["2. Construction Tranches", "A construction-linked plan means the bank disburses your loan in stages. Map out your expected staging dates and amounts in the 'Disbursements & Prepayments' tab. Mark your final scheduled disbursement clearly.", ""],
    ["3. Adding Extra Prepayments", "If you plan to make lump-sum payments, add them in the prepayment section. The tracker will instantly shorten your loan duration and save you interest.", ""],
    ["4. Reading the Ledger", "Click 'Generate Auto-Schedule' from the Menu. The amortization ledger recalculates dynamically based on partial final disbursements or prepayments.", ""],
    ["5. Refreshing Data", "If you change your configurations, ensure you re-run the 'Generate Auto-Schedule' script.", ""],
    ["", "", ""],
    ["⚠️ Important Note", "This tool generates estimates based on fixed algorithms. Always consult your bank statements for exact day-to-day interest accruals.", ""]
  ];
  
  instructionsSheet.getRange(3, 1, instructions.length, 3).setValues(instructions);
  instructionsSheet.getRange("A4:A15").setFontWeight("bold");
  instructionsSheet.getRange("A4").setFontSize(14).setFontColor("#ea4335"); 
  instructionsSheet.getRange("A12").setFontSize(12).setFontColor("#fbbc04"); 
  instructionsSheet.setColumnWidth(1, 200);
  instructionsSheet.setColumnWidth(2, 600);
  instructionsSheet.getRange("B6:B14").setWrap(true);
  instructionsSheet.getRange("A1:C20").setBackground("#f8f9fa");
  instructionsSheet.setHiddenGridlines(true);

  // ==========================================
  // 1. Config Sheet
  let configSheet = ss.getSheetByName('Config');
  if(!configSheet) configSheet = ss.insertSheet('Config', 1);
  configSheet.clear();
  
  configSheet.getRange('A1:B13').setBackground('#f8fafc').setFontFamily('Inter');
  
  configSheet.getRange('A1').setValue('LOAN CONFIGURATION').setFontWeight('bold').setFontColor('#3b82f6').setFontSize(14);
  configSheet.getRange('A2').setValue('Total Loan Amount (INR)');
  configSheet.getRange('B2').setValue(100000);
  configSheet.getRange('A3').setValue('Annual Interest Rate (%)');
  configSheet.getRange('B3').setValue(8.5);
  configSheet.getRange('A4').setValue('Duration (Months)');
  configSheet.getRange('B4').setValue(120);
  configSheet.getRange('A5').setValue('Start Date (MM/DD/YYYY)');
  configSheet.getRange('B5').setValue('05/01/2026');
  
  configSheet.getRange('A7').setValue('DASHBOARD OUTPUTS').setFontWeight('bold').setFontColor('#10b981').setFontSize(14);
  configSheet.getRange('A8').setValue('Fixed Monthly EMI');
  configSheet.getRange('A9').setValue('Total Interest Paid');
  configSheet.getRange('A10').setValue('Total Principal Paid');
  configSheet.getRange('A11').setValue('Early Payoff Impact');
  
  configSheet.getRange('B2:B5').setBackground('#ffffff');
  configSheet.getRange('B8:B11').setBackground('#e2e8f0');
  configSheet.autoResizeColumns(1, 2);
  
  // ==========================================
  // 2. Input Sheet
  let inputSheet = ss.getSheetByName('Disbursements & Prepayments');
  if(!inputSheet) inputSheet = ss.insertSheet('Disbursements & Prepayments', 2);
  inputSheet.clear();
  
  inputSheet.getRange('A2').setValue('CONSTRUCTION TRANCHES').setFontWeight('bold');
  inputSheet.getRange('A3').setValue('Date');
  inputSheet.getRange('B3').setValue('Amount (INR)');
  inputSheet.getRange('C3').setValue('Final Disb.? (TRUE)');
  
  inputSheet.getRange('E2').setValue('EXTRA PREPAYMENTS').setFontWeight('bold');
  inputSheet.getRange('E3').setValue('Date');
  inputSheet.getRange('F3').setValue('Amount (INR)');
  
  inputSheet.getRange('A3:C3').setBackground('#1e293b').setFontColor('#ffffff').setFontWeight('bold');
  inputSheet.getRange('E3:F3').setBackground('#1e293b').setFontColor('#ffffff').setFontWeight('bold');
  inputSheet.autoResizeColumns(1, 6);
  
  // ==========================================
  // 3. Ledger Sheet
  let ledgerSheet = ss.getSheetByName('Ledger');
  if(!ledgerSheet) ledgerSheet = ss.insertSheet('Ledger', 3);
  ledgerSheet.clear();
  
  const headers = ['Month Name', 'Opening Balance', 'Disbursed Added', 'Final Disb.?', 'Fixed EMI', 'Extra Principal', 'Interest Paid', 'Principal Paid', 'Closing Balance'];
  ledgerSheet.getRange('A1:I1')
    .setValues([headers])
    .setBackground('#0f172a')
    .setFontColor('#ffffff')
    .setFontWeight('bold');
  
  ledgerSheet.autoResizeColumns(1, 9);
  
  SpreadsheetApp.getUi().alert("Setup Complete! Read the Instructions tab, fill in your Config, then click 'Generate Auto-Schedule' from the Menu!");
}

function generateSchedule() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const configSheet = ss.getSheetByName('Config');
  const inputSheet = ss.getSheetByName('Disbursements & Prepayments');
  const ledgerSheet = ss.getSheetByName('Ledger');
  
  if(!configSheet || !inputSheet || !ledgerSheet) {
    SpreadsheetApp.getUi().alert("Missing core tabs. Please run 'Step 1: Init & Build Sheets' first.");
    return;
  }
  
  // Extract configuration parameters
  const P = parseFloat(configSheet.getRange('B2').getValue());
  const R = parseFloat(configSheet.getRange('B3').getValue());
  const N = parseInt(configSheet.getRange('B4').getValue());
  const startDate = configSheet.getRange('B5').getValue(); 
  
  if(!P || !R || !N || !startDate || !(startDate instanceof Date)) {
    SpreadsheetApp.getUi().alert("Please ensure Loan Amount, Rate, Duration, and Start Date are formatted correctly.");
    return;
  }
  
  // Fixed EMI Base Calculation
  const r = (R / 100) / 12;
  const fixedEmi = P * r * Math.pow(1 + r, N) / (Math.pow(1 + r, N) - 1);
  configSheet.getRange('B8').setValue(fixedEmi).setNumberFormat('₹#,##0.00');
  
  // Parse Construction Tranches
  const tranches = [];
  const trancheData = inputSheet.getRange('A4:C200').getValues();
  for(let i=0; i<trancheData.length; i++) {
    const row = trancheData[i];
    if(row[0] && row[1]) {
      const dt = new Date(row[0]);
      if(dt instanceof Date && !isNaN(dt)) {
        tranches.push({ year: dt.getFullYear(), month: dt.getMonth(), amount: parseFloat(row[1]) || 0, isFinal: row[2] === true });
      }
    }
  }
  
  // Parse Extra Principal
  const extras = [];
  const extraData = inputSheet.getRange('E4:F200').getValues();
  for(let i=0; i<extraData.length; i++) {
    const row = extraData[i];
    if(row[0] && row[1]) {
      const dt = new Date(row[0]);
      if(dt instanceof Date && !isNaN(dt)) {
        extras.push({ year: dt.getFullYear(), month: dt.getMonth(), amount: parseFloat(row[1]) || 0 });
      }
    }
  }
  
  // ---------------------------------------------------------
  // CORE ENGINE 
  // ---------------------------------------------------------
  const schedule = [];
  const startM = startDate.getMonth();
  const startY = startDate.getFullYear();
  const monthNames = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
  
  // Create base skeleton (Run out exactly N months)
  for (let i = 0; i < N; i++) {
    let currentM = (startM + i) % 12;
    let currentY = startY + Math.floor((startM + i) / 12);
    
    let matchDisb = 0;
    let matchFinal = false;
    let matchExtra = 0;
    
    tranches.forEach(t => {
      if(t.year === currentY && t.month === currentM) {
        matchDisb += t.amount;
        if(t.isFinal) matchFinal = true;
      }
    });

    extras.forEach(e => {
      if(e.year === currentY && e.month === currentM) {
        matchExtra += e.amount;
      }
    });
    
    schedule.push({
      id: i,
      label: `${monthNames[currentM]} ${currentY}`,
      disbursement: matchDisb,
      extra: matchExtra,
      opening: 0,
      interest: 0,
      principalPaid: 0,
      closing: 0,
      isCompleted: false,
      isFinalDisb: matchFinal
    });
  }
  
  let totalInterest = 0;
  let totalPrincipal = 0;
  let isDisbursementFrozen = false;
  let activeRows = [];
  let lastActiveId = -1;

  for (let i = 0; i < schedule.length; i++) {
    const row = schedule[i];

    if (i === 0) row.opening = 0; 
    else row.opening = schedule[i-1].closing;

    row.isCompleted = false;

    if (isDisbursementFrozen && i !== 0) row.disbursement = 0;
    if (row.isFinalDisb) isDisbursementFrozen = true;

    // Graceful Payoff Termination lock
    if (isDisbursementFrozen && i > 0 && schedule[i-1].closing <= 0) {
      row.interest = 0;
      row.principalPaid = 0;
      row.closing = 0;
      row.isCompleted = true;
    } else {
      const balanceForInterest = row.opening + row.disbursement;
      row.interest = Math.max(0, balanceForInterest * r);

      let plannedPayment = fixedEmi;

      if (isDisbursementFrozen) {
        const maxPrincipalNeeded = balanceForInterest;
        if (plannedPayment > maxPrincipalNeeded + row.interest - row.extra) {
          plannedPayment = maxPrincipalNeeded + row.interest - row.extra;
          if (plannedPayment < 0) plannedPayment = 0;
        }
      }

      row.principalPaid = plannedPayment + row.extra - row.interest;
      
      if (isDisbursementFrozen && row.principalPaid > balanceForInterest) {
        row.principalPaid = balanceForInterest;
      }

      row.closing = balanceForInterest - row.principalPaid;
      
      totalInterest += row.interest;
      totalPrincipal += row.principalPaid;
      lastActiveId = i;
    }

    activeRows.push([
      row.label,
      row.opening,
      row.disbursement,
      row.isFinalDisb ? "TRUE" : "",
      row.isCompleted ? 0 : fixedEmi,
      row.extra,
      row.interest,
      row.principalPaid,
      row.closing
    ]);
  }
  
  // ---------------------------------------------------------
  // DOM PRINTING
  // ---------------------------------------------------------
  
  const numRowsToClear = ledgerSheet.getMaxRows() - 1;
  if(numRowsToClear > 0) {
    ledgerSheet.getRange(2, 1, numRowsToClear, 9).clearContent();
  }
  
  if(activeRows.length > 0) {
    ledgerSheet.getRange(2, 1, activeRows.length, 1).setNumberFormat('@');
    ledgerSheet.getRange(2, 4, activeRows.length, 1).setNumberFormat('@');
    
    ledgerSheet.getRange(2, 1, activeRows.length, 9).setValues(activeRows);
    
    ledgerSheet.getRange(2, 2, activeRows.length, 2).setNumberFormat('₹#,##0.00'); 
    ledgerSheet.getRange(2, 5, activeRows.length, 5).setNumberFormat('₹#,##0.00'); 
  }
  
  configSheet.getRange('B9').setValue(totalInterest).setNumberFormat('₹#,##0.00');
  configSheet.getRange('B10').setValue(totalPrincipal).setNumberFormat('₹#,##0.00');
  
  if (lastActiveId !== -1 && lastActiveId < N - 1 && isDisbursementFrozen) {
     const saved = (N - 1) - lastActiveId;
     configSheet.getRange('B11').setValue(`${saved} Months Savings!`).setFontColor('#10b981').setFontWeight('bold');
  } else {
     configSheet.getRange('B11').setValue(`Standard Fixed Term`).setFontColor('#64748b').setFontWeight('normal');
  }
  
  SpreadsheetApp.getUi().alert("Schedule Generated Successfully!");
}
