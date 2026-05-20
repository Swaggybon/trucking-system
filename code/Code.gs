/**
 * REYNA ADVANCED TRACKER FOR TRUCKING BUSINESS - ENHANCED VERSION
 * Complete Trucking Management System 
 * Google Apps Script Backend
 */

const SHEETS = {
  DRIVERS: 'Drivers',
  HELPERS: 'Helpers',
  TRUCKS: 'Trucks',
  TRIPS: 'Trips',
  CUSTOMERS: 'Customers',
  EXPENSES: 'Expenses',
  ROUTES: 'Routes',
  PAYMENTS: 'Payments',
  SETTINGS: 'Settings'
};

function initializeSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  try {
    let sheet = ss.getSheetByName(SHEETS.DRIVERS);
    if (!sheet) {
      sheet = ss.insertSheet(SHEETS.DRIVERS);
      sheet.appendRow(['Driver ID', 'Driver Name', 'License Number', 'Contact Number', 'Address', 'Driver Rate', 'Status', 'Date Added']);
      sheet.getRange('A1:H1').setFontWeight('bold').setBackground('#1565c0').setFontColor('#ffffff');
    }

    sheet = ss.getSheetByName(SHEETS.HELPERS);
    if (!sheet) {
      sheet = ss.insertSheet(SHEETS.HELPERS);
      sheet.appendRow(['Helper ID', 'Helper Name', 'Contact Number', 'Address', 'Default Rate', 'Status', 'Date Added']);
      sheet.getRange('A1:G1').setFontWeight('bold').setBackground('#1565c0').setFontColor('#ffffff');
    }

    sheet = ss.getSheetByName(SHEETS.TRUCKS);
    if (!sheet) {
      sheet = ss.insertSheet(SHEETS.TRUCKS);
      sheet.appendRow(['Truck ID', 'Plate Number', 'Model/Type', 'Status', 'Date Added']);
      sheet.getRange('A1:E1').setFontWeight('bold').setBackground('#1565c0').setFontColor('#ffffff');
    }
    
    sheet = ss.getSheetByName(SHEETS.TRIPS);
    if (!sheet) {
      sheet = ss.insertSheet(SHEETS.TRIPS);
      sheet.appendRow(['Trip ID', 'Date', 'Driver ID', 'Driver Name', 'Customer Name', 'Origin', 'Destination', 'Distance', 'Cargo Type', 'Weight', 'Trip Rate', 'Fuel Cost', 'Toll Fee', 'Meal Allowance', 'Other Expenses', 'Total Expenses', 'Gross Income', 'Net Profit', 'Payment Status', 'Trip Status', 'Notes', 'Trucks Data', 'Helpers Data', 'Driver Pay', 'Customer Subsidy', 'VAT Status']);
      sheet.getRange('A1:Z1').setFontWeight('bold').setBackground('#1565c0').setFontColor('#ffffff');
    }
    
    sheet = ss.getSheetByName(SHEETS.CUSTOMERS);
    if (!sheet) {
      sheet = ss.insertSheet(SHEETS.CUSTOMERS);
      sheet.appendRow(['Customer ID', 'Customer Name', 'Company Name', 'Contact Number', 'Email', 'Address', 'Credit Limit', 'Current Balance', 'Payment Terms', 'Status', 'Date Added']);
      sheet.getRange('A1:K1').setFontWeight('bold').setBackground('#1565c0').setFontColor('#ffffff');
    }
    
    sheet = ss.getSheetByName(SHEETS.EXPENSES);
    if (!sheet) {
      sheet = ss.insertSheet(SHEETS.EXPENSES);
      sheet.appendRow(['Expense ID', 'Date', 'Category', 'Description', 'Amount', 'Paid By', 'Payment Method', 'Receipt Number', 'Notes']);
      sheet.getRange('A1:I1').setFontWeight('bold').setBackground('#1565c0').setFontColor('#ffffff');
    }
    
    sheet = ss.getSheetByName(SHEETS.PAYMENTS);
    if (!sheet) {
      sheet = ss.insertSheet(SHEETS.PAYMENTS);
      sheet.appendRow(['Payment ID', 'Customer ID', 'Customer Name', 'Payment Date', 'Amount', 'Payment Method', 'Reference Number', 'Notes', 'Timestamp']);
      sheet.getRange('A1:I1').setFontWeight('bold').setBackground('#1565c0').setFontColor('#ffffff');
    }
    
    sheet = ss.getSheetByName(SHEETS.ROUTES);
    if (!sheet) {
      sheet = ss.insertSheet(SHEETS.ROUTES);
      sheet.appendRow(['Route ID', 'Origin', 'Destination', 'Distance', 'Base Rate', 'Fuel Cost Estimate', 'Toll Fee', 'Estimated Time']);
      sheet.getRange('A1:H1').setFontWeight('bold').setBackground('#1565c0').setFontColor('#ffffff');
    }
    
    sheet = ss.getSheetByName(SHEETS.SETTINGS);
    if (!sheet) {
      sheet = ss.insertSheet(SHEETS.SETTINGS);
      sheet.appendRow(['Setting Name', 'Value']);
      sheet.getRange('A1:B1').setFontWeight('bold').setBackground('#1565c0').setFontColor('#ffffff');
      sheet.appendRow(['Company Name', 'Reyna Trucking Business']);
      sheet.appendRow(['Company Address', '']);
      sheet.appendRow(['Company TIN', '']);
      sheet.appendRow(['Base Rate per km', '50']);
      sheet.appendRow(['Fuel Price per Liter', '60']);
      sheet.appendRow(['Average Fuel Consumption (km/L)', '10']);
    }
    
    return { success: true, message: 'Sheets initialized successfully' };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Reyna Advanced Tracker')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getDashboardData(filterType, customStartDate, customEndDate) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const requiredSheets = [SHEETS.DRIVERS, SHEETS.HELPERS, SHEETS.TRUCKS, SHEETS.TRIPS, SHEETS.CUSTOMERS, SHEETS.EXPENSES, SHEETS.PAYMENTS];
    let missingSheets = [];
    
    for (let sheetName of requiredSheets) {
      if (!ss.getSheetByName(sheetName)) missingSheets.push(sheetName);
    }
    if (missingSheets.length > 0) initializeSheets();
    
    const dateRange = getDateRange(filterType, customStartDate, customEndDate);
    const result = {
      drivers: getSheetData(SHEETS.DRIVERS),
      helpers: getSheetData(SHEETS.HELPERS),
      trucks: getSheetData(SHEETS.TRUCKS),
      trips: getSheetData(SHEETS.TRIPS).reverse(), 
      customers: getSheetData(SHEETS.CUSTOMERS),
      expenses: getSheetData(SHEETS.EXPENSES).reverse(),
      routes: getSheetData(SHEETS.ROUTES),
      payments: getSheetData(SHEETS.PAYMENTS).reverse(),
      settings: getSettingsData(),
      dateRange: dateRange
    };
    
    result.analytics = calculateAnalytics(result, dateRange);
    return JSON.parse(JSON.stringify(result));
    
  } catch (error) {
    return JSON.parse(JSON.stringify({ error: error.toString() }));
  }
}

function getDateRange(filterType, customStartDate, customEndDate) {
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  let startDate, endDate;
  
  switch(filterType) {
    case 'today':
      startDate = new Date(today); endDate = new Date(today); endDate.setHours(23, 59, 59, 999); break;
    case 'yesterday':
      startDate = new Date(today); startDate.setDate(startDate.getDate() - 1); endDate = new Date(startDate); endDate.setHours(23, 59, 59, 999); break;
    case 'lastWeek':
      startDate = new Date(today); startDate.setDate(startDate.getDate() - 7); endDate = new Date(today); endDate.setHours(23, 59, 59, 999); break;
    case 'month':
      startDate = new Date(today.getFullYear(), today.getMonth(), 1); endDate = new Date(today); endDate.setHours(23, 59, 59, 999); break;
    case 'year':
      startDate = new Date(today.getFullYear(), 0, 1); endDate = new Date(today); endDate.setHours(23, 59, 59, 999); break;
    case 'custom':
      startDate = new Date(customStartDate); endDate = new Date(customEndDate); endDate.setHours(23, 59, 59, 999); break;
    default:
      startDate = new Date(today.getFullYear(), today.getMonth(), 1); endDate = new Date(today); endDate.setHours(23, 59, 59, 999);
  }
  return { startDate: startDate.toISOString(), endDate: endDate.toISOString(), filterType: filterType };
}

function getSheetData(sheetName) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) return [];
    
    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    if (lastRow <= 1 || lastCol === 0) return [];
    
    const data = sheet.getRange(1, 1, lastRow, lastCol).getValues();
    const headers = data[0];
    const rows = data.slice(1);
    
    return rows.filter(row => {
      const firstCell = row[0];
      return !(firstCell === null || firstCell === undefined || firstCell === '' || (typeof firstCell === 'string' && firstCell.trim() === ''));
    }).map(row => {
      const obj = {};
      headers.forEach((header, index) => {
        let value = row[index];
        if (value instanceof Date) obj[header] = value;
        else if (typeof value === 'number') obj[header] = value;
        else if (typeof value === 'string') obj[header] = value.trim();
        else obj[header] = '';
      });
      return obj;
    });
  } catch (error) { return []; }
}

function getSettingsData() {
  try {
    const data = getSheetData(SHEETS.SETTINGS);
    const settings = {};
    data.forEach(row => {
      if (row['Setting Name'] && row['Value'] !== undefined && row['Value'] !== '') {
        settings[row['Setting Name']] = row['Value'];
      }
    });
    return settings;
  } catch (error) { return {}; }
}

function parseDate(dateValue) {
  if (!dateValue) return null;
  if (dateValue instanceof Date) return dateValue;
  if (typeof dateValue === 'string') {
    const parsed = new Date(dateValue);
    if (!isNaN(parsed.getTime())) return parsed;
  }
  if (typeof dateValue === 'number') {
    const excelEpoch = new Date(1900, 0, 1);
    return new Date(excelEpoch.getTime() + (dateValue - 2) * 24 * 60 * 60 * 1000);
  }
  return null;
}

function addTruck(truckData) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.TRUCKS);
    const truckId = 'TRK' + String(sheet.getLastRow()).padStart(4, '0');
    sheet.appendRow([truckId, truckData.plate, truckData.model || '', 'Active', new Date().toLocaleDateString()]);
    return { success: true, truckId };
  } catch (error) { return { success: false, error: error.toString() }; }
}

function addHelper(helperData) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.HELPERS);
    const helperId = 'HLP' + String(sheet.getLastRow()).padStart(4, '0');
    sheet.appendRow([helperId, helperData.name, helperData.contact || '', helperData.address || '', helperData.rate || 0, 'Active', new Date().toLocaleDateString()]);
    return { success: true, helperId };
  } catch (error) { return { success: false, error: error.toString() }; }
}

function addDriver(driverData) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.DRIVERS);
    const driverId = 'DRV' + String(sheet.getLastRow()).padStart(5, '0');
    sheet.appendRow([driverId, driverData.driverName, driverData.licenseNumber, driverData.contactNumber, driverData.address || '', driverData.driverRate, 'Active', new Date().toLocaleDateString()]);
    return { success: true, driverId };
  } catch (error) { return { success: false, error: error.toString() }; }
}

function addCustomer(customerData) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.CUSTOMERS);
    const customerId = 'CUST' + String(sheet.getLastRow()).padStart(5, '0');
    sheet.appendRow([customerId, customerData.customerName, customerData.companyName || '', customerData.contactNumber, customerData.email || '', customerData.address || '', customerData.creditLimit || 0, 0, customerData.paymentTerms || 'COD', 'Active', new Date().toLocaleDateString()]);
    return { success: true, customerId };
  } catch (error) { return { success: false, error: error.toString() }; }
}

function addExpense(expenseData) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.EXPENSES);
    const expenseId = 'EXP' + String(sheet.getLastRow()).padStart(5, '0');
    sheet.appendRow([expenseId, expenseData.date, expenseData.category, expenseData.description, expenseData.amount, expenseData.paidBy || '', expenseData.paymentMethod || 'Cash', expenseData.receiptNumber || '', expenseData.notes || '']);
    return { success: true, expenseId };
  } catch (error) { return { success: false, error: error.toString() }; }
}

function addPayment(paymentData) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.PAYMENTS);
    const paymentId = 'PAY' + String(sheet.getLastRow()).padStart(5, '0');
    sheet.appendRow([paymentId, paymentData.customerId, paymentData.customerName, paymentData.paymentDate, paymentData.amount, paymentData.paymentMethod, paymentData.referenceNumber || '', paymentData.notes || '', new Date().toLocaleString()]);
    return { success: true, paymentId };
  } catch (error) { return { success: false, error: error.toString() }; }
}

function addTrip(tripData) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.TRIPS);
    const tripId = 'TRP' + String(sheet.getLastRow()).padStart(5, '0');
    
    const rowData = [
      tripId, tripData.date, tripData.driverId, tripData.driverName, tripData.customerName, tripData.origin, tripData.destination, tripData.distance, tripData.cargoType, tripData.weight, tripData.tripRate, tripData.fuelCost, tripData.tollFee, tripData.mealAllowance, tripData.otherExpenses, tripData.totalExpenses, tripData.grossIncome, tripData.netProfit, tripData.paymentStatus, tripData.tripStatus, tripData.notes || '', tripData.trucksData || '', tripData.helpersData || '[]', tripData.driverPay || 0, tripData.customerSubsidy || 0, tripData.vatStatus || 'VAT'
    ];
    sheet.appendRow(rowData);
    return { success: true, tripId };
  } catch (error) { return { success: false, error: error.toString() }; }
}

function calculateTripPricing(origin, destination, distance, weight) {
  try {
    const settings = getSettingsData();
    const routes = getSheetData(SHEETS.ROUTES);
    const matchingRoute = routes.find(r => r['Origin'] === origin && r['Destination'] === destination);
    
    let baseRate = parseFloat(settings['Base Rate per km'] || 50) * parseFloat(distance || 0);
    let fuelCost = 0; let tollFee = 0;
    
    if (matchingRoute) {
      baseRate = parseFloat(String(matchingRoute['Base Rate']).replace(/[^0-9.-]/g, '')) || baseRate;
      fuelCost = parseFloat(String(matchingRoute['Fuel Cost Estimate']).replace(/[^0-9.-]/g, '')) || 0;
      tollFee = parseFloat(String(matchingRoute['Toll Fee']).replace(/[^0-9.-]/g, '')) || 0;
    } else {
      const fuelPrice = parseFloat(settings['Fuel Price per Liter'] || 60);
      const fuelConsumption = parseFloat(settings['Average Fuel Consumption (km/L)'] || 10);
      fuelCost = (parseFloat(distance || 0) / fuelConsumption) * fuelPrice;
    }
    
    const weightAdjustment = baseRate * ((parseFloat(weight || 0) / 1000) * 0.1);
    const totalRate = baseRate + weightAdjustment;
    const estimatedExpenses = fuelCost + tollFee + 500;
    const suggestedPrice = totalRate + estimatedExpenses + (totalRate * 0.2);
    
    return { baseRate: totalRate.toFixed(2), fuelCost: fuelCost.toFixed(2), tollFee: tollFee.toFixed(2), mealAllowance: 500, estimatedExpenses: estimatedExpenses.toFixed(2), suggestedPrice: suggestedPrice.toFixed(2), estimatedProfit: (suggestedPrice - estimatedExpenses).toFixed(2) };
  } catch (error) { return { baseRate: '0.00', fuelCost: '0.00', tollFee: '0.00', mealAllowance: 500, estimatedExpenses: '0.00', suggestedPrice: '0.00', estimatedProfit: '0.00' }; }
}

function generatePayrollInvoice(employeeName, role, periodStart, periodEnd) {
  try {
    const trips = getSheetData(SHEETS.TRIPS);
    const settings = getSettingsData();
    const isHelper = (role === 'helper');
    let grossEarnings = 0;
    
    const periodTrips = trips.filter(trip => {
      const tripDate = parseDate(trip['Date']);
      if (!tripDate) return false;
      const start = new Date(periodStart); const end = new Date(periodEnd);
      end.setHours(23, 59, 59, 999);
      if (tripDate < start || tripDate > end) return false;
      
      if (isHelper) {
        try {
          const helpers = JSON.parse(trip['Helpers Data'] || '[]');
          const helper = helpers.find(h => h.name === employeeName);
          if (helper) { trip._tempPay = parseFloat(helper.pay || 0); return true; }
        } catch(e) {}
        return false;
      } else {
        if (trip['Driver Name'] === employeeName) { trip._tempPay = parseFloat(trip['Driver Pay'] || 0); return true; }
        return false;
      }
    });
    
    periodTrips.forEach(trip => { grossEarnings += trip._tempPay || 0; });
    const mockDriver = { 'Driver Name': employeeName + (isHelper ? ' (Staff)' : ''), 'License Number': isHelper ? 'N/A' : 'See Records' };
    
    return { success: true, html: generatePayrollInvoiceHTML(mockDriver, periodTrips, periodStart, periodEnd, grossEarnings, settings) };
  } catch (error) { return { success: false, error: error.toString() }; }
}

function generatePayrollInvoiceHTML(driver, trips, periodStart, periodEnd, grossEarnings, settings) {
  const companyName = settings['Company Name'] || 'Reyna Trucking Business';
  const companyAddress = settings['Company Address'] || '';
  let tripsHtml = '';
  
  trips.forEach(trip => {
    tripsHtml += `<tr>
        <td style="color: #1565c0; border-bottom: 1px solid #eee; padding: 10px;">${parseDate(trip['Date']).toLocaleDateString('en-PH')}</td>
        <td style="color: #1565c0; border-bottom: 1px solid #eee; padding: 10px;">${trip['Origin']} → ${trip['Destination']}</td>
        <td style="color: #1565c0; font-weight: 600; border-bottom: 1px solid #eee; padding: 10px;">₱${(trip._tempPay || 0).toLocaleString('en-PH', {minimumFractionDigits: 2})}</td>
      </tr>`;
  });
  
  return `
    <div style="font-family: Arial; padding: 20px;">
      <h2 style="text-align: center; color: #1565c0; border-bottom: 2px solid #1565c0; padding-bottom: 10px;">${companyName}</h2>
      <h3 style="text-align: center; color: #1565c0;">PAYROLL SUMMARY</h3>
      <div style="background: #e3f2fd; padding: 15px; border-radius: 8px; margin: 20px 0;">
        <p><strong>Employee:</strong> ${driver['Driver Name']}</p>
        <p><strong>Period:</strong> ${new Date(periodStart).toLocaleDateString('en-PH')} - ${new Date(periodEnd).toLocaleDateString('en-PH')}</p>
      </div>
      <table style="width: 100%; border-collapse: collapse; margin-bottom: 20px;">
        <tr style="background: #1565c0; color: white;">
          <th style="padding: 10px; text-align:left;">Date</th><th style="padding: 10px; text-align:left;">Route</th><th style="padding: 10px; text-align:left;">Pay</th>
        </tr>
        ${tripsHtml}
      </table>
      <div style="text-align: right; font-size: 20px; font-weight: bold; color: #1565c0; padding: 15px; background: #e3f2fd; border-radius: 8px;">
        TOTAL EARNINGS: ₱${parseFloat(grossEarnings).toLocaleString('en-PH', {minimumFractionDigits: 2})}
      </div>
    </div>`;
}

function getTripInvoice(tripId) {
  try {
    const trips = getSheetData(SHEETS.TRIPS);
    const settings = getSettingsData();
    const customers = getSheetData(SHEETS.CUSTOMERS);
    
    const trip = trips.find(t => t['Trip ID'] === tripId);
    if (!trip) return { success: false, error: 'Trip not found' };
    
    // Safely grab customer or fallback to empty object if not found
    const customer = customers.find(c => c['Customer Name'] === trip['Customer Name']) || {};
    
    const payload = { 
      success: true, 
      trip: trip, 
      customer: customer, 
      settings: settings 
    };

    // FIX: This safely sanitizes Google Date objects so they don't return 'null' to the frontend
    return JSON.parse(JSON.stringify(payload));
    
  } catch (error) { 
    return { success: false, error: error.toString() }; 
  }
}

// -----------------------------------------------------
// NEW ACCOUNTING SAFE ANALYTICS
// -----------------------------------------------------
function calculateAnalytics(data, dateRange) {
  try {
    const trips = data.trips || [];
    const expenses = data.expenses || [];
    const customers = data.customers || [];
    const payments = data.payments || [];
    
    const startDateObj = new Date(dateRange.startDate);
    const endDateObj = new Date(dateRange.endDate);
    
    const filteredTrips = trips.filter(trip => { try { const d = parseDate(trip['Date']); return d && d >= startDateObj && d <= endDateObj; } catch(e) { return false; } });
    const filteredExpenses = expenses.filter(exp => { try { const d = parseDate(exp['Date']); return d && d >= startDateObj && d <= endDateObj; } catch(e) { return false; } });
    const filteredPayments = payments.filter(p => { try { const d = parseDate(p['Payment Date']); return d && d >= startDateObj && d <= endDateObj; } catch(e) { return false; } });
    
    // Revenue = Total Billed to Client (Rate + Subsidy)
    const totalRevenue = filteredTrips.reduce((sum, trip) => sum + (parseFloat(String(trip['Gross Income']).replace(/[^0-9.-]/g, '')) || 0), 0);
    
    // Direct Costs / Cost of Services (Fuel, Tolls, Meals, Driver Pay, Helper Pay per trip)
    const costOfServices = filteredTrips.reduce((sum, trip) => sum + (parseFloat(String(trip['Total Expenses']).replace(/[^0-9.-]/g, '')) || 0), 0);
    
    // Gross Profit = Revenue - Cost of Services
    const grossProfit = totalRevenue - costOfServices;
    
    // Operating Expenses = General Office/Maintenance Overhead (From the Expenses Tab)
    const operatingExpenses = filteredExpenses.reduce((sum, exp) => sum + (parseFloat(String(exp['Amount']).replace(/[^0-9.-]/g, '')) || 0), 0);
    
    // Net Profit = Gross Profit - Operating Expenses
    const totalNetProfit = grossProfit - operatingExpenses;
    
    const totalTrips = filteredTrips.length;
    const totalPaymentsReceived = filteredPayments.reduce((sum, p) => sum + (parseFloat(String(p['Amount']).replace(/[^0-9.-]/g, '')) || 0), 0);
    
    const accountReceivables = calculateAccountReceivables(customers, trips, payments);
    
    return {
      totalRevenue, costOfServices, grossProfit, operatingExpenses, totalNetProfit, totalTrips, totalPaymentsReceived,
      grossMargin: totalRevenue > 0 ? ((grossProfit / totalRevenue) * 100).toFixed(2) : 0,
      profitMargin: totalRevenue > 0 ? ((totalNetProfit / totalRevenue) * 100).toFixed(2) : 0,
      expenseBreakdown: calculateExpenseBreakdown(filteredExpenses),
      monthlyTrends: calculateTrends(trips, expenses, dateRange.filterType),
      topRoutes: calculateTopRoutes(filteredTrips),
      driverPerformance: calculateDriverPerformance(filteredTrips),
      accountReceivables,
      topCreditors: accountReceivables.filter(ar => ar.balance > 0).sort((a, b) => b.balance - a.balance).slice(0, 10),
      totalReceivables: accountReceivables.reduce((sum, ar) => sum + ar.balance, 0),
      avgRevenuePerTrip: totalTrips > 0 ? (totalRevenue / totalTrips).toFixed(2) : 0
    };
  } catch (error) { return {}; }
}

function calculateAccountReceivables(customers, trips, payments) {
  const receivables = [];
  customers.forEach(customer => {
    const customerId = customer['Customer ID'];
    const customerName = customer['Customer Name'];
    const customerTrips = trips.filter(trip => trip['Customer Name'] === customerName);
    const totalBilled = customerTrips.reduce((sum, trip) => sum + (parseFloat(String(trip['Gross Income']).replace(/[^0-9.-]/g, '')) || 0), 0);
    const customerPayments = payments.filter(payment => payment['Customer ID'] === customerId);
    const totalPaid = customerPayments.reduce((sum, payment) => sum + (parseFloat(String(payment['Amount']).replace(/[^0-9.-]/g, '')) || 0), 0);
    const balance = totalBilled - totalPaid;
    if (totalBilled > 0 || balance !== 0) {
      receivables.push({ customerId, customerName, totalBilled, totalPaid, balance, creditLimit: parseFloat(String(customer['Credit Limit']).replace(/[^0-9.-]/g, '')) || 0, paymentTerms: customer['Payment Terms'] || 'COD' });
    }
  });
  return receivables;
}

function calculateExpenseBreakdown(expenses) {
  const breakdown = {};
  expenses.forEach(exp => {
    const category = exp['Category'] || 'Other';
    const amount = parseFloat(String(exp['Amount']).replace(/[^0-9.-]/g, '')) || 0;
    breakdown[category] = (breakdown[category] || 0) + amount;
  });
  return breakdown;
}

function calculateTrends(trips, expenses, filterType) {
  const trends = []; const today = new Date(); let periods = 6; let periodType = 'month';
  switch(filterType) {
    case 'today': case 'yesterday': periods = 7; periodType = 'day'; break;
    case 'lastWeek': periods = 4; periodType = 'week'; break;
    case 'year': periods = 12; periodType = 'month'; break;
    default: periods = 6; periodType = 'month';
  }
  for (let i = periods - 1; i >= 0; i--) {
    let targetDate, periodStart, periodEnd, label;
    if (periodType === 'day') {
      targetDate = new Date(today.getFullYear(), today.getMonth(), today.getDate() - i);
      periodStart = new Date(targetDate); periodEnd = new Date(targetDate); periodEnd.setHours(23, 59, 59, 999);
      label = targetDate.toLocaleDateString('en-US', { month: 'short', day: 'numeric' });
    } else if (periodType === 'week') {
      targetDate = new Date(today.getFullYear(), today.getMonth(), today.getDate() - (i * 7));
      periodStart = new Date(targetDate); periodEnd = new Date(targetDate); periodEnd.setDate(periodEnd.getDate() + 6);
      label = `Week ${periods - i}`;
    } else {
      targetDate = new Date(today.getFullYear(), today.getMonth() - i, 1);
      periodStart = new Date(targetDate); periodEnd = new Date(targetDate.getFullYear(), targetDate.getMonth() + 1, 0);
      label = targetDate.toLocaleDateString('en-US', { month: 'short', year: 'numeric' });
    }
    const periodTrips = trips.filter(trip => { try { const d = parseDate(trip['Date']); return d && d >= periodStart && d <= periodEnd; } catch (e) { return false; } });
    const periodExpenses = expenses.filter(exp => { try { const d = parseDate(exp['Date']); return d && d >= periodStart && d <= periodEnd; } catch (e) { return false; } });
    
    const revenue = periodTrips.reduce((sum, trip) => sum + (parseFloat(String(trip['Gross Income']).replace(/[^0-9.-]/g, '')) || 0), 0);
    const expenseTotal = periodExpenses.reduce((sum, exp) => sum + (parseFloat(String(exp['Amount']).replace(/[^0-9.-]/g, '')) || 0), 0);
    
    trends.push({ period: label, revenue, expenses: expenseTotal, profit: revenue - expenseTotal, trips: periodTrips.length });
  }
  return trends;
}

function calculateTopRoutes(trips) {
  const routes = {};
  trips.forEach(trip => {
    const route = `${trip['Origin']} → ${trip['Destination']}`;
    if (!routes[route]) routes[route] = { route, count: 0, revenue: 0 };
    routes[route].count++;
    routes[route].revenue += parseFloat(String(trip['Gross Income']).replace(/[^0-9.-]/g, '')) || 0;
  });
  return Object.values(routes).sort((a, b) => b.count - a.count).slice(0, 5);
}

function calculateDriverPerformance(trips) {
  const drivers = {};
  trips.forEach(trip => {
    const driverName = trip['Driver Name'];
    if (!drivers[driverName]) drivers[driverName] = { name: driverName, trips: 0, revenue: 0, profit: 0 };
    drivers[driverName].trips++;
    drivers[driverName].revenue += parseFloat(String(trip['Gross Income']).replace(/[^0-9.-]/g, '')) || 0;
    drivers[driverName].profit += parseFloat(String(trip['Net Profit']).replace(/[^0-9.-]/g, '')) || 0;
  });
  return Object.values(drivers).sort((a, b) => b.revenue - a.revenue).slice(0, 5);
}

function getCustomerStatement(customerId) {
  try {
    const trips = getSheetData(SHEETS.TRIPS); const payments = getSheetData(SHEETS.PAYMENTS); const customers = getSheetData(SHEETS.CUSTOMERS);
    const customer = customers.find(c => c['Customer ID'] === customerId);
    if (!customer) return { success: false, error: 'Customer not found' };
    const customerTrips = trips.filter(trip => trip['Customer Name'] === customer['Customer Name']);
    const customerPayments = payments.filter(payment => payment['Customer ID'] === customerId);
    
    const transactions = [];
    customerTrips.forEach(trip => { const d = parseDate(trip['Date']); if(d) transactions.push({ date: d, type: 'Invoice', reference: trip['Trip ID'], description: `${trip['Origin']} → ${trip['Destination']}`, debit: parseFloat(String(trip['Gross Income']).replace(/[^0-9.-]/g, '')) || 0, credit: 0 }); });
    customerPayments.forEach(payment => { const d = parseDate(payment['Payment Date']); if(d) transactions.push({ date: d, type: 'Payment', reference: payment['Payment ID'], description: payment['Notes'] || 'Payment received', debit: 0, credit: parseFloat(String(payment['Amount']).replace(/[^0-9.-]/g, '')) || 0 }); });
    transactions.sort((a, b) => a.date - b.date);
    let balance = 0; transactions.forEach(trans => { balance += trans.debit - trans.credit; trans.balance = balance; });
    return { success: true, customer, transactions, currentBalance: balance };
  } catch (error) { return { success: false, error: error.toString() }; }
}

function generateReports(filterType, customStartDate, customEndDate) {
  try {
    const data = getDashboardData(filterType, customStartDate, customEndDate);
    if (!data || data.error) return { success: false, error: data.error || 'Failed to load data' };
    return { success: true, reports: { incomeStatement: generateIncomeStatement(data), trialBalance: generateTrialBalance(data), profitAndLoss: generateProfitAndLoss(data), expensesReport: generateExpensesReport(data), customerReport: generateCustomerReport(data), driversReport: generateDriversReport(data), accountsReceivable: generateAccountsReceivableReport(data), paymentsReport: generatePaymentsReport(data), dateRange: data.dateRange } };
  } catch (error) { return { success: false, error: error.toString() }; }
}

function generateProfitAndLoss(data) {
  const analytics = data.analytics;
  return {
    companyName: data.settings['Company Name'] || 'Reyna Trucking Business', reportTitle: 'PROFIT AND LOSS STATEMENT', periodStart: formatDate(data.dateRange.startDate), periodEnd: formatDate(data.dateRange.endDate),
    sections: [
      { title: 'REVENUE', items: [ { label: 'Total Freight Revenue (Inc. Subsidies)', amount: analytics.totalRevenue } ], total: { label: 'Total Revenue', amount: analytics.totalRevenue } },
      { title: 'COST OF SERVICES', items: [ { label: 'Direct Trip Costs (Fuel, Tolls, Driver & Helper Pay)', amount: analytics.costOfServices } ], total: { label: 'Total Cost of Services', amount: analytics.costOfServices } },
      { title: 'GROSS PROFIT', items: [], total: { label: 'Gross Profit', amount: analytics.grossProfit, isBold: true } },
      { title: 'OPERATING EXPENSES', items: Object.entries(analytics.expenseBreakdown).map(([category, amount]) => ({ label: category, amount: amount })), total: { label: 'Total Operating Expenses', amount: analytics.operatingExpenses } },
      { title: 'NET INCOME', items: [ { label: 'Gross Profit', amount: analytics.grossProfit }, { label: 'Less: Operating Expenses', amount: analytics.operatingExpenses, isNegative: true } ], total: { label: 'Net Income', amount: analytics.totalNetProfit, isGrandTotal: true, percentage: analytics.totalRevenue > 0 ? ((analytics.totalNetProfit / analytics.totalRevenue) * 100).toFixed(2) + '% of Revenue' : '0%' } }
    ],
    summary: { totalRevenue: analytics.totalRevenue, costOfServices: analytics.costOfServices, grossProfit: analytics.grossProfit, grossProfitMargin: analytics.grossMargin, operatingExpenses: analytics.operatingExpenses, netIncome: analytics.totalNetProfit, netProfitMargin: analytics.profitMargin }
  };
}

function generateIncomeStatement(data) {
  const analytics = data.analytics;
  return {
    companyName: data.settings['Company Name'] || 'Reyna Trucking Business', reportTitle: 'INCOME STATEMENT',
    sections: [
      { title: 'REVENUE', items: [ { label: 'Gross Income', amount: analytics.totalRevenue } ], total: { label: 'Total Revenue', amount: analytics.totalRevenue } },
      { title: 'EXPENSES', items: [ { label: 'Direct Trip Costs', amount: analytics.costOfServices }, { label: 'Operating Expenses', amount: analytics.operatingExpenses } ], total: { label: 'Total Expenses', amount: analytics.costOfServices + analytics.operatingExpenses } },
      { title: 'NET INCOME', items: [], total: { label: 'Net Income', amount: analytics.totalNetProfit, isGrandTotal: true } }
    ]
  };
}

function generateTrialBalance(data) {
  const analytics = data.analytics;
  const accounts = [
    { account: 'ASSETS', debit: 0, credit: 0, isHeader: true },
    { account: 'Accounts Receivable', debit: analytics.totalReceivables, credit: 0 },
    { account: 'Cash', debit: analytics.totalPaymentsReceived, credit: 0 },
    { account: 'EQUITY', debit: 0, credit: 0, isHeader: true },
    { account: 'Retained Earnings', debit: 0, credit: analytics.totalNetProfit },
    { account: 'REVENUE', debit: 0, credit: 0, isHeader: true },
    { account: 'Freight Revenue', debit: 0, credit: analytics.totalRevenue },
    { account: 'EXPENSES', debit: 0, credit: 0, isHeader: true },
    { account: 'Direct Trip Costs (COGS)', debit: analytics.costOfServices, credit: 0 },
    { account: 'Operating Expenses', debit: analytics.operatingExpenses, credit: 0 }
  ];
  return { companyName: data.settings['Company Name'] || 'Reyna', reportTitle: 'TRIAL BALANCE', accounts: accounts, totalDebit: accounts.reduce((sum, acc) => sum + (acc.debit || 0), 0), totalCredit: accounts.reduce((sum, acc) => sum + (acc.credit || 0), 0) };
}

function formatDate(dateValue) {
  if (!dateValue) return '-';
  try { return new Date(dateValue).toLocaleDateString('en-PH', { year: 'numeric', month: 'long', day: 'numeric' }); } catch (e) { return dateValue; }
}

function generateExpensesReport(data) {
  const startDate = new Date(data.dateRange.startDate); const endDate = new Date(data.dateRange.endDate);
  const filteredExpenses = data.expenses.filter(exp => { const d = parseDate(exp['Date']); return d && d >= startDate && d <= endDate; });
  return { companyName: data.settings['Company Name'] || 'Reyna', reportTitle: 'EXPENSES REPORT', expenses: filteredExpenses.map(exp => ({ date: exp['Date'], expenseId: exp['Expense ID'], category: exp['Category'], description: exp['Description'], amount: parseFloat(String(exp['Amount']).replace(/[^0-9.-]/g, '')) || 0, paidBy: exp['Paid By'], paymentMethod: exp['Payment Method'] })), summary: data.analytics.expenseBreakdown, totalExpenses: data.analytics.operatingExpenses };
}

function generateCustomerReport(data) {
  const customerDetails = data.customers.map(customer => {
    const customerTrips = data.trips.filter(t => t['Customer Name'] === customer['Customer Name']);
    const customerPayments = data.payments.filter(p => p['Customer ID'] === customer['Customer ID']);
    const totalBilled = customerTrips.reduce((sum, trip) => sum + (parseFloat(String(trip['Gross Income']).replace(/[^0-9.-]/g, '')) || 0), 0);
    const totalPaid = customerPayments.reduce((sum, payment) => sum + (parseFloat(String(payment['Amount']).replace(/[^0-9.-]/g, '')) || 0), 0);
    return { customerId: customer['Customer ID'], customerName: customer['Customer Name'], companyName: customer['Company Name'], contactNumber: customer['Contact Number'], totalTrips: customerTrips.length, totalBilled: totalBilled, totalPaid: totalPaid, balance: totalBilled - totalPaid, creditLimit: parseFloat(String(customer['Credit Limit']).replace(/[^0-9.-]/g, '')) || 0, paymentTerms: customer['Payment Terms'], status: customer['Status'] };
  });
  return { companyName: data.settings['Company Name'] || 'Reyna', reportTitle: 'CUSTOMER REPORT', customers: customerDetails, totalCustomers: data.customers.length, activeCustomers: data.customers.filter(c => c['Status'] === 'Active').length };
}

function generateDriversReport(data) {
  const startDate = new Date(data.dateRange.startDate); const endDate = new Date(data.dateRange.endDate);
  const filteredTrips = data.trips.filter(trip => { const d = parseDate(trip['Date']); return d && d >= startDate && d <= endDate; });
  const driverDetails = data.drivers.map(driver => {
    const driverTrips = filteredTrips.filter(t => t['Driver ID'] === driver['Driver ID']);
    const totalRevenue = driverTrips.reduce((sum, trip) => sum + (parseFloat(String(trip['Gross Income']).replace(/[^0-9.-]/g, '')) || 0), 0);
    const totalProfit = driverTrips.reduce((sum, trip) => sum + (parseFloat(String(trip['Net Profit']).replace(/[^0-9.-]/g, '')) || 0), 0);
    const estimatedPay = driverTrips.reduce((sum, trip) => sum + (parseFloat(String(trip['Driver Pay']).replace(/[^0-9.-]/g, '')) || 0), 0);
    return { driverId: driver['Driver ID'], driverName: driver['Driver Name'], licenseNumber: driver['License Number'], contactNumber: driver['Contact Number'], totalTrips: driverTrips.length, totalRevenue: totalRevenue, totalProfit: totalProfit, estimatedPay: estimatedPay, avgRevenuePerTrip: driverTrips.length > 0 ? (totalRevenue / driverTrips.length) : 0, status: driver['Status'] };
  });
  return { companyName: data.settings['Company Name'] || 'Reyna', reportTitle: 'DRIVERS PERFORMANCE REPORT', drivers: driverDetails, totalDrivers: data.drivers.length, activeDrivers: data.drivers.filter(d => d['Status'] === 'Active').length };
}

function generateAccountsReceivableReport(data) {
  return {
    companyName: data.settings['Company Name'] || 'Reyna', reportTitle: 'ACCOUNTS RECEIVABLE REPORT',
    receivables: data.analytics.accountReceivables.map(ar => ({ customerId: ar.customerId, customerName: ar.customerName, totalBilled: ar.totalBilled, totalPaid: ar.totalPaid, balance: ar.balance, creditLimit: ar.creditLimit, paymentTerms: ar.paymentTerms, utilizationPercent: ar.creditLimit > 0 ? ((ar.balance / ar.creditLimit) * 100).toFixed(2) : 0 })),
    totalReceivables: data.analytics.totalReceivables, totalBilled: data.analytics.accountReceivables.reduce((sum, ar) => sum + ar.totalBilled, 0), totalPaid: data.analytics.accountReceivables.reduce((sum, ar) => sum + ar.totalPaid, 0)
  };
}

function generatePaymentsReport(data) {
  const startDate = new Date(data.dateRange.startDate); const endDate = new Date(data.dateRange.endDate);
  const filteredPayments = data.payments.filter(payment => { const d = parseDate(payment['Payment Date']); return d && d >= startDate && d <= endDate; });
  const paymentsByMethod = {};
  filteredPayments.forEach(payment => { const method = payment['Payment Method'] || 'Cash'; const amount = parseFloat(String(payment['Amount']).replace(/[^0-9.-]/g, '')) || 0; paymentsByMethod[method] = (paymentsByMethod[method] || 0) + amount; });
  return {
    companyName: data.settings['Company Name'] || 'Reyna', reportTitle: 'PAYMENTS RECEIVED REPORT',
    payments: filteredPayments.map(payment => ({ paymentId: payment['Payment ID'], paymentDate: payment['Payment Date'], customerId: payment['Customer ID'], customerName: payment['Customer Name'], amount: parseFloat(String(payment['Amount']).replace(/[^0-9.-]/g, '')) || 0, paymentMethod: payment['Payment Method'], referenceNumber: payment['Reference Number'], notes: payment['Notes'] })),
    totalPayments: data.analytics.totalPaymentsReceived, paymentsByMethod: paymentsByMethod, totalTransactions: filteredPayments.length
  };
}
function updateTripInServer(tripData) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Trips");
  var data = sheet.getDataRange().getValues();
  var tripId = tripData.tripId;

  // Loop through the sheet to find the row with the matching Trip ID
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] == tripId) {
      var row = i + 1;
      
      // Update the specific cells in that row
      // sheet.getRange(row, columnNumber)
      sheet.getRange(row, 2).setValue(tripData.date);            // Col B: Date
      sheet.getRange(row, 3).setValue(tripData.driverName);      // Col C: Driver
      sheet.getRange(row, 4).setValue(tripData.customerName);    // Col D: Customer
      sheet.getRange(row, 5).setValue(tripData.origin);          // Col E: Origin
      sheet.getRange(row, 6).setValue(tripData.destination);     // Col F: Destination
      sheet.getRange(row, 7).setValue(tripData.cargoType);       // Col G: Cargo
      sheet.getRange(row, 8).setValue(tripData.weight);          // Col H: Weight
      sheet.getRange(row, 9).setValue(tripData.tripRate);        // Col I: Base Rate
      sheet.getRange(row, 10).setValue(tripData.customerSubsidy);// Col J: Subsidy
      sheet.getRange(row, 11).setValue(tripData.vatStatus);      // Col K: VAT/Non-VAT
      sheet.getRange(row, 12).setValue(tripData.fuelCost);       // Col L: Fuel
      sheet.getRange(row, 13).setValue(tripData.tollFee);        // Col M: Toll
      sheet.getRange(row, 14).setValue(tripData.mealAllowance);  // Col N: Meal
      sheet.getRange(row, 15).setValue(tripData.otherExpenses);  // Col O: Other
      sheet.getRange(row, 16).setValue(tripData.driverPay);      // Col P: Driver Pay
      sheet.getRange(row, 17).setValue(tripData.grossIncome);    // Col Q: TOTAL BILLED
      sheet.getRange(row, 18).setValue(tripData.netProfit);      // Col R: NET PROFIT
      sheet.getRange(row, 19).setValue(tripData.notes);          // Col S: Notes
      sheet.getRange(row, 20).setValue(tripData.trucksData);     // Col T: Trucks
      sheet.getRange(row, 21).setValue(tripData.helpersData);    // Col U: Helpers JSON
      
      return { success: true };
    }
  }
  return { success: false, error: "Trip ID " + tripId + " not found." };
}