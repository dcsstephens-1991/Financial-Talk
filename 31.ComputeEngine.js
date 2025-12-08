/**
 * ComputeEngine.js (Name-Based Totals)
 * Uses the same normalized-key mapping as MonthSync.
 * Ensures section totals ALWAYS match Settings and Overview.
 */

function ComputeEngine() {
  return {
    updateOverview: updateOverviewTotals
  };
}

function updateOverviewTotals() {
  const ss = SpreadsheetApp.getActive();
  const shOv = ss.getSheetByName("Overview");
  if (!shOv) return;

  const period = shOv.getRange("B2").getDisplayValue().trim();
  if (!period) return;

  // Use the new name-based MonthSync fetcher
  const dataMap = MonthSync().fetchData(ss, period);
  if (!dataMap) return;

  // -------------------------------
  // SECTION DEFINITIONS
  // -------------------------------

  const blocks = {
    "RESIDENCE": [
      "Cable / Satellite","Electricity","Furnishing / Appliances","Gas / Oil",
      "Home / Rental Insurance","Home & Hardware","Insurance","Internet",
      "Lawn / Garden","Maintenance / Improvements","Mortgage / Rent","Phone",
      "Residence Fee(s)","Storage","Water / Sewer / Trash"
    ],

    "TRANSPORTATION": [
      "Auto Insurance","Automotive, Fuel, Maintenance & Fees","Car Payments",
      "Fuel","Parking Spot","Public Transportation","Rental Car"
    ],

    "DAILY LIVING": [
      "Child Care","Cleaning","Clothing","Dining Out","Eating Out","Entertainment",
      "Gifts & Donations","Groceries","Pet Supplies","Salon / Barber","Services",
      "Subscriptions","Travel","Gains","Electronics","Miscellaneous"
    ],

    "BANKING": ["ATM Withdraw","ATM Deposit","Bank Fees","Cash"],

    "HEALTH": ["Gym Membership","Health Insurance","Life Insurance","Health Care","Veterinarian"],

    "VACATION": ["Cruise Fare","Pet Boarding","Travel","Air Fare"],

    "DEBT": [
      "Credit Card Payment","Installment (Payment Plan)","Installment Fee (Payment Plan Fee)",
      "Line of Credit","Loan","Personal Loan","Taxes"
    ],

    "INCOME": [
      "Bonus / Award","Education Loan (Deposit)","Government Income","Income","Interest Earned",
      "Pension","Refunds / Reimbursements","Savings (Withdrawal)","Self-Employment",
      "Transfer (Between Acc/Bank)"
    ],

    "SAVINGS": [
      "Basic Savings Account (BSA)","Defined Benefit Pension Plan (DBPP)",
      "Defined Contribution Pension Plan (DCPP)","First Home Savings Account (FHSA)",
      "High Interest Savings Account (HISA)","Joint Savings Account (JSA)",
      "Locked-in Retirement Account (LIRA)","Registered Disability Savings Plan (RDSP)",
      "Registered Education Savings Plan (RESP)","Registered Retirement Income Fund (RRIF)",
      "Registered Retirement Savings Plan (RRSP)","Registered Savings Account (RSA)",
      "Tax-Free Savings Account (TFSA)","Vacation"
    ]
  };

  // -------------------------------
  // CALCULATE TOTALS BY NAME
  // -------------------------------

  const totals = {
    sections: {},
    overall: 0
  };

  for (const section in blocks) {
    let sum = 0;
    for (const item of blocks[section]) {
      const key = normalizeKey_(item);
      sum += dataMap[key] || 0;
    }
    totals.sections[section] = sum;
  }

  // -------------------------------
  // WRITE TOTALS INTO OVERVIEW H60:I68
  // -------------------------------
  const order = [
    "RESIDENCE","TRANSPORTATION","DAILY LIVING","BANKING",
    "HEALTH","VACATION","DEBT","INCOME","SAVINGS"
  ];

  const labels = order.map(x => [x]);
  const values = order.map(x => [totals.sections[x] || 0]);

  shOv.getRange(60, 8, labels.length, 1).setValues(labels);
  shOv.getRange(60, 9, values.length, 1).setValues(values);
}
