// Excel Sheet Analyzer - Live Processing
let excelData = null;
let columnMapping = {};

// Initialize when page loads
document.addEventListener('DOMContentLoaded', function() {
    const fileInput = document.getElementById('fileInput');
    const processBtn = document.getElementById('process-btn');
    
    fileInput.addEventListener('change', handleFileUpload);
    processBtn.addEventListener('click', startAnalysis);
    
    // Add click handlers for operation cards
    document.querySelectorAll('.operation-card').forEach(card => {
        card.addEventListener('click', function() {
            const operation = this.dataset.operation;
            handleOperation(operation);
        });
    });
});

// File Upload Handler
function handleFileUpload(event) {
    const file = event.target.files[0];
    if (!file) return;
    
    const fileName = file.name.toLowerCase();
    const isCSV = fileName.endsWith('.csv');
    const isExcel = fileName.endsWith('.xlsx') || fileName.endsWith('.xls');
    
    if (!isCSV && !isExcel) {
        alert('कृपया CSV या Excel file (.csv, .xlsx, .xls) upload करें');
        return;
    }
    
    const reader = new FileReader();
    reader.onload = function(e) {
        try {
            let jsonData;
            
            if (isCSV) {
                // Handle CSV files
                const csvText = e.target.result;
                jsonData = parseCSV(csvText);
            } else {
                // Handle Excel files
                const data = new Uint8Array(e.target.result);
                const workbook = XLSX.read(data, { type: 'array' });
                const sheet = workbook.Sheets[workbook.SheetNames[0]];
                jsonData = XLSX.utils.sheet_to_json(sheet);
            }
            
            if (jsonData.length === 0) {
                alert('File empty hai ya data nahi mila');
                return;
            }
            
            excelData = jsonData;
            showDataPreview(jsonData, file.name);
            
        } catch (error) {
            alert('File read karne mein error: ' + error.message);
            console.error('File reading error:', error);
        }
    };
    
    if (isCSV) {
        reader.readAsText(file);
    } else {
        reader.readAsArrayBuffer(file);
    }
}

// Parse CSV function
function parseCSV(csvText) {
    const lines = csvText.split('\n').filter(line => line.trim());
    if (lines.length === 0) return [];
    
    const headers = lines[0].split(',').map(h => h.trim().replace(/"/g, ''));
    return lines.slice(1).map(line => {
        const values = line.split(',').map(v => v.trim().replace(/"/g, ''));
        const obj = {};
        headers.forEach((header, index) => {
            obj[header] = values[index] || '';
        });
        return obj;
    });
}

// Show Data Preview
function showDataPreview(data, fileName) {
    const previewSection = document.getElementById('preview-section');
    const fileInfo = document.getElementById('file-info');
    const dataSample = document.getElementById('data-sample');
    const processBtn = document.getElementById('process-btn');
    
    // Show preview section
    previewSection.style.display = 'block';
    
    // Get column names
    const columns = Object.keys(data[0]);
    
    // Show file info
    fileInfo.innerHTML = `
        <h3>📄 File Information</h3>
        <p><strong>File Name:</strong> ${fileName}</p>
        <p><strong>Total Rows:</strong> ${data.length}</p>
        <p><strong>Columns:</strong> ${columns.length}</p>
        <p><strong>Column Names:</strong> ${columns.join(', ')}</p>
    `;
    
    // Show sample data (first 5 rows)
    const sampleRows = data.slice(0, 5);
    let tableHTML = `
        <h3>📋 Data Sample (First 5 rows)</h3>
        <table>
            <thead>
                <tr>${columns.map(col => `<th>${col}</th>`).join('')}</tr>
            </thead>
            <tbody>
                ${sampleRows.map(row => 
                    `<tr>${columns.map(col => `<td>${row[col] || ''}</td>`).join('')}</tr>`
                ).join('')}
            </tbody>
        </table>
    `;
    
    dataSample.innerHTML = tableHTML;
    
    // Show process button
    processBtn.style.display = 'block';
}

// Start Analysis
function startAnalysis() {
    if (!excelData) {
        alert('Pehle file upload करें');
        return;
    }
    
    // Show dashboard section
    const dashboardSection = document.getElementById('dashboard-section');
    dashboardSection.style.display = 'block';
    
    // Generate basic stats
    generateBasicStats();
    
    // Scroll to dashboard
    dashboardSection.scrollIntoView({ behavior: 'smooth' });
}

// Generate Basic Stats
function generateBasicStats() {
    const statsGrid = document.getElementById('stats-grid');
    const columns = Object.keys(excelData[0]);
    
    // Find numeric columns
    const numericColumns = columns.filter(col => {
        return excelData.some(row => {
            const value = parseFloat(row[col]);
            return !isNaN(value) && value > 0;
        });
    });
    
    // Find date columns
    const dateColumns = columns.filter(col => {
        return excelData.some(row => {
            const value = row[col];
            return value && !isNaN(Date.parse(value));
        });
    });
    
    statsGrid.innerHTML = `
        <div class="stat-card">
            <h3>${excelData.length}</h3>
            <p>Total Records</p>
        </div>
        <div class="stat-card">
            <h3>${columns.length}</h3>
            <p>Total Columns</p>
        </div>
        <div class="stat-card">
            <h3>${numericColumns.length}</h3>
            <p>Numeric Columns</p>
        </div>
        <div class="stat-card">
            <h3>${dateColumns.length}</h3>
            <p>Date Columns</p>
        </div>
    `;
}

// Handle Operations
function handleOperation(operation) {
    // Remove active class from all cards
    document.querySelectorAll('.operation-card').forEach(card => {
        card.classList.remove('active');
    });
    
    // Add active class to clicked card
    event.target.closest('.operation-card').classList.add('active');
    
    const resultsArea = document.getElementById('results-area');
    resultsArea.classList.add('has-content');
    
    switch(operation) {
        case 'summary':
            showDataSummary();
            break;
        case 'admissions':
            showAdmissionsAnalysis();
            break;
        case 'installments':
            showInstallmentsAnalysis();
            break;
        case 'filter':
            showFilterOptions();
            break;
        case 'groupby':
            showGroupByOptions();
            break;
        case 'charts':
            showChartOptions();
            break;
        case 'calculations':
            showCalculationOptions();
            break;
        case 'export':
            showExportOptions();
            break;
    }
}

// Show Data Summary
function showDataSummary() {
    const resultsArea = document.getElementById('results-area');
    
    resultsArea.innerHTML = `
        <h3>📊 Data Summary</h3>
        
        <div class="summary-overview">
            <p>Select specific analysis from the operation cards above:</p>
            <ul>
                <li><strong>🎓 Admissions Analysis:</strong> ₹10,000 transactions by month</li>
                <li><strong>💰 Installments Analysis:</strong> ₹7,000 / split same day by month</li>
                <li><strong>🔍 Filter & Search:</strong> Filter data by conditions</li>
                <li><strong>📊 Group Analysis:</strong> Group by columns and analyze</li>
                <li><strong>📉 Charts & Graphs:</strong> Visualize your data</li>
            </ul>
        </div>
        
        <div class="column-analysis">
            <h4>📋 Column Analysis</h4>
            ${generateColumnAnalysis()}
        </div>
    `;
}

// Show Admissions Analysis
function showAdmissionsAnalysis() {
    const resultsArea = document.getElementById('results-area');
    
    // Admission Analysis - ₹10,000 transactions by month
    const admissionAnalysis = analyzeAdmissionsByMonth();
    
    resultsArea.innerHTML = `
        <h3>🎓 Admissions Analysis</h3>
        
        <div class="admission-analysis">
            <h4>₹10,000 Transactions by Month</h4>
            ${admissionAnalysis.html}
        </div>
    `;
}

// Show Installments Analysis
function showInstallmentsAnalysis() {
    const resultsArea = document.getElementById('results-area');
    
    // Installment Analysis - ₹7,000 transactions and split same day payments
    const installmentAnalysis = analyzeInstallmentsByMonth();
    
    resultsArea.innerHTML = `
        <h3>💰 Installments Analysis</h3>
        
        <div class="installment-analysis">
            <h4>₹7,000 / Split Same Day by Month</h4>
            ${installmentAnalysis.html}
        </div>
    `;
}

// Analyze Admissions by Month
function analyzeAdmissionsByMonth() {
    if (!excelData) return { html: '<p>No data available</p>', data: {} };
    
    const columns = Object.keys(excelData[0]);
    
    // Try to find amount and date columns
    const amountColumns = columns.filter(col => 
        col.toLowerCase().includes('amount') || 
        col.toLowerCase().includes('credit') ||
        col.toLowerCase().includes('fee') ||
        col.toLowerCase().includes('payment')
    );
    
    const dateColumns = columns.filter(col => 
        col.toLowerCase().includes('date') || 
        col.toLowerCase().includes('time')
    );
    
    if (amountColumns.length === 0 || dateColumns.length === 0) {
        return {
            html: `
                <div class="error-message">
                    <p>⚠️ Amount या Date column नहीं मिला</p>
                    <p>Available columns: ${columns.join(', ')}</p>
                    <p>कृपया column names check करें</p>
                </div>
            `,
            data: {}
        };
    }
    
    // Use first found columns
    const amountCol = amountColumns[0];
    const dateCol = dateColumns[0];
    
    // Analyze admissions (₹10,000)
    const monthlyAdmissions = {};
    let totalAdmissions = 0;
    const admissionDetails = [];
    
    excelData.forEach((row, index) => {
        const amount = parseFloat(row[amountCol]);
        const dateValue = row[dateCol];
        
        if (amount === 10000 && dateValue) {
            const date = new Date(dateValue);
            if (!isNaN(date.getTime())) {
                const monthKey = `${date.getFullYear()}-${(date.getMonth() + 1).toString().padStart(2, '0')}`;
                const monthName = date.toLocaleDateString('en-US', { month: 'long', year: 'numeric' });
                
                if (!monthlyAdmissions[monthKey]) {
                    monthlyAdmissions[monthKey] = {
                        count: 0,
                        monthName: monthName,
                        details: []
                    };
                }
                
                monthlyAdmissions[monthKey].count++;
                monthlyAdmissions[monthKey].details.push({
                    date: date.toISOString().split('T')[0],
                    amount: amount,
                    row: index + 1
                });
                
                totalAdmissions++;
                admissionDetails.push({
                    date: date.toISOString().split('T')[0],
                    month: monthName,
                    amount: amount,
                    row: index + 1
                });
            }
        }
    });
    
    // Generate HTML
    const sortedMonths = Object.keys(monthlyAdmissions).sort();
    
    let html = `
        <div class="admission-summary">
            <div class="total-admissions">
                <h3>${totalAdmissions}</h3>
                <p>Total Admissions Found</p>
                <small>Amount: ₹${(totalAdmissions * 10000).toLocaleString('en-IN')}</small>
            </div>
        </div>
        
        <div class="monthly-breakdown">
            <h5>📅 Month-wise Breakdown:</h5>
            ${sortedMonths.length > 0 ? `
                <div class="month-cards">
                    ${sortedMonths.map(monthKey => {
                        const data = monthlyAdmissions[monthKey];
                        return `
                            <div class="month-card">
                                <h4>${data.monthName}</h4>
                                <div class="count">${data.count}</div>
                                <p>Admissions</p>
                                <small>₹${(data.count * 10000).toLocaleString('en-IN')}</small>
                            </div>
                        `;
                    }).join('')}
                </div>
                
                <div class="details-table">
                    <h5>📋 Detailed List:</h5>
                    <table>
                        <thead>
                            <tr>
                                <th>Date</th>
                                <th>Month</th>
                                <th>Amount</th>
                                <th>Row #</th>
                            </tr>
                        </thead>
                        <tbody>
                            ${admissionDetails.map(detail => `
                                <tr>
                                    <td>${detail.date}</td>
                                    <td>${detail.month}</td>
                                    <td>₹${detail.amount.toLocaleString('en-IN')}</td>
                                    <td>${detail.row}</td>
                                </tr>
                            `).join('')}
                        </tbody>
                    </table>
                </div>
            ` : '<p>कोई ₹10,000 का admission नहीं मिला</p>'}
        </div>
        
        <div class="column-info">
            <p><strong>Used Columns:</strong></p>
            <p>Amount Column: <code>${amountCol}</code></p>
            <p>Date Column: <code>${dateCol}</code></p>
        </div>
    `;
    
    return { html, data: monthlyAdmissions };
}

// Analyze Installments by Month
function analyzeInstallmentsByMonth() {
    if (!excelData) return { html: '<p>No data available</p>', data: {} };
    
    const columns = Object.keys(excelData[0]);
    
    // Try to find amount and date columns
    const amountColumns = columns.filter(col => 
        col.toLowerCase().includes('amount') || 
        col.toLowerCase().includes('credit') ||
        col.toLowerCase().includes('fee') ||
        col.toLowerCase().includes('payment')
    );
    
    const dateColumns = columns.filter(col => 
        col.toLowerCase().includes('date') || 
        col.toLowerCase().includes('time')
    );
    
    if (amountColumns.length === 0 || dateColumns.length === 0) {
        return {
            html: `
                <div class="error-message">
                    <p>⚠️ Amount या Date column नहीं मिला</p>
                    <p>Available columns: ${columns.join(', ')}</p>
                    <p>कृपया column names check करें</p>
                </div>
            `,
            data: {}
        };
    }
    
    // Use first found columns
    const amountCol = amountColumns[0];
    const dateCol = dateColumns[0];
    
    // Group transactions by date first to detect split payments
    const dailyTransactions = {};
    
    excelData.forEach((row, index) => {
        const amount = parseFloat(row[amountCol]);
        const dateValue = row[dateCol];
        
        if (amount > 0 && dateValue) {
            const date = new Date(dateValue);
            if (!isNaN(date.getTime())) {
                const dateKey = date.toISOString().split('T')[0]; // YYYY-MM-DD format
                
                if (!dailyTransactions[dateKey]) {
                    dailyTransactions[dateKey] = [];
                }
                
                dailyTransactions[dateKey].push({
                    amount: amount,
                    date: date,
                    row: index + 1,
                    originalRow: row
                });
            }
        }
    });
    
    // Analyze installments (₹7,000 direct or split same day totaling ₹7,000)
    const monthlyInstallments = {};
    let totalInstallments = 0;
    const installmentDetails = [];
    
    // Check each day for installments
    Object.keys(dailyTransactions).forEach(dateKey => {
        const dayTransactions = dailyTransactions[dateKey];
        const date = new Date(dateKey);
        const monthKey = `${date.getFullYear()}-${(date.getMonth() + 1).toString().padStart(2, '0')}`;
        const monthName = date.toLocaleDateString('en-US', { month: 'long', year: 'numeric' });
        
        // Check for direct ₹7,000 payments
        const directInstallments = dayTransactions.filter(t => t.amount === 7000);
        
        // Check for split payments that total ₹7,000
        const otherTransactions = dayTransactions.filter(t => t.amount !== 7000 && t.amount !== 10000);
        const splitInstallments = findSplitInstallments(otherTransactions, 7000);
        
        // Process direct installments
        directInstallments.forEach(installment => {
            if (!monthlyInstallments[monthKey]) {
                monthlyInstallments[monthKey] = {
                    count: 0,
                    monthName: monthName,
                    details: []
                };
            }
            
            monthlyInstallments[monthKey].count++;
            monthlyInstallments[monthKey].details.push({
                date: dateKey,
                amount: 7000,
                type: 'Direct',
                transactions: [installment],
                row: installment.row
            });
            
            totalInstallments++;
            installmentDetails.push({
                date: dateKey,
                month: monthName,
                amount: 7000,
                type: 'Direct ₹7,000',
                transactions: `Row ${installment.row}`,
                row: installment.row
            });
        });
        
        // Process split installments
        splitInstallments.forEach(splitGroup => {
            if (!monthlyInstallments[monthKey]) {
                monthlyInstallments[monthKey] = {
                    count: 0,
                    monthName: monthName,
                    details: []
                };
            }
            
            monthlyInstallments[monthKey].count++;
            monthlyInstallments[monthKey].details.push({
                date: dateKey,
                amount: 7000,
                type: 'Split',
                transactions: splitGroup,
                row: splitGroup.map(t => t.row).join(', ')
            });
            
            totalInstallments++;
            installmentDetails.push({
                date: dateKey,
                month: monthName,
                amount: 7000,
                type: 'Split Payment',
                transactions: splitGroup.map(t => `₹${t.amount} (Row ${t.row})`).join(' + '),
                row: splitGroup.map(t => t.row).join(', ')
            });
        });
    });
    
    // Generate HTML
    const sortedMonths = Object.keys(monthlyInstallments).sort();
    
    let html = `
        <div class="installment-summary">
            <div class="total-installments">
                <h3>${totalInstallments}</h3>
                <p>Total Installments Found</p>
                <small>Amount: ₹${(totalInstallments * 7000).toLocaleString('en-IN')}</small>
            </div>
        </div>
        
        <div class="monthly-breakdown">
            <h5>📅 Month-wise Breakdown:</h5>
            ${sortedMonths.length > 0 ? `
                <div class="month-cards">
                    ${sortedMonths.map(monthKey => {
                        const data = monthlyInstallments[monthKey];
                        return `
                            <div class="month-card installment-card">
                                <h4>${data.monthName}</h4>
                                <div class="count">${data.count}</div>
                                <p>Installments</p>
                                <small>₹${(data.count * 7000).toLocaleString('en-IN')}</small>
                            </div>
                        `;
                    }).join('')}
                </div>
                
                <div class="details-table">
                    <h5>📋 Detailed List:</h5>
                    <table>
                        <thead>
                            <tr>
                                <th>Date</th>
                                <th>Month</th>
                                <th>Amount</th>
                                <th>Type</th>
                                <th>Details</th>
                            </tr>
                        </thead>
                        <tbody>
                            ${installmentDetails.map(detail => `
                                <tr>
                                    <td>${detail.date}</td>
                                    <td>${detail.month}</td>
                                    <td>₹${detail.amount.toLocaleString('en-IN')}</td>
                                    <td><span class="type-badge ${detail.type.includes('Direct') ? 'direct' : 'split'}">${detail.type}</span></td>
                                    <td>${detail.transactions}</td>
                                </tr>
                            `).join('')}
                        </tbody>
                    </table>
                </div>
            ` : '<p>कोई ₹7,000 का installment नहीं मिला</p>'}
        </div>
        
        <div class="column-info">
            <p><strong>Used Columns:</strong></p>
            <p>Amount Column: <code>${amountCol}</code></p>
            <p>Date Column: <code>${dateCol}</code></p>
            <p><strong>Detection Logic:</strong> Direct ₹7,000 payments + Split same-day payments totaling ₹7,000</p>
        </div>
    `;
    
    return { html, data: monthlyInstallments };
}

// Helper function to find split installments that total target amount
function findSplitInstallments(transactions, targetAmount) {
    const splitGroups = [];
    
    // Try all combinations of 2 or more transactions that sum to target amount
    for (let i = 0; i < transactions.length; i++) {
        for (let j = i + 1; j < transactions.length; j++) {
            // Check pairs
            if (transactions[i].amount + transactions[j].amount === targetAmount) {
                splitGroups.push([transactions[i], transactions[j]]);
            }
            
            // Check triplets
            for (let k = j + 1; k < transactions.length; k++) {
                if (transactions[i].amount + transactions[j].amount + transactions[k].amount === targetAmount) {
                    splitGroups.push([transactions[i], transactions[j], transactions[k]]);
                }
            }
        }
    }
    
    return splitGroups;
}

// Generate Column Analysis
function generateColumnAnalysis() {
    const columns = Object.keys(excelData[0]);
    
    return `
        <div class="columns-grid">
            ${columns.map(col => {
                const sampleValues = excelData.slice(0, 3).map(row => row[col]).filter(val => val);
                const uniqueCount = new Set(excelData.map(row => row[col])).size;
                
                return `
                    <div class="column-card">
                        <h5>${col}</h5>
                        <p>Unique values: ${uniqueCount}</p>
                        <small>Sample: ${sampleValues.join(', ')}</small>
                    </div>
                `;
            }).join('')}
        </div>
    `;
}

// Show Filter Options with Command Input
function showFilterOptions() {
    const resultsArea = document.getElementById('results-area');
    
    resultsArea.innerHTML = `
        <h3>🔍 Filter & Search Commands</h3>
        
        <div class="command-input-section">
            <div class="input-container">
                <label for="command-input">Enter Analysis Command:</label>
                <textarea id="command-input" placeholder="Type your command here... 
Examples:
- How many admissions happened in each month?
- What is the total fee collection?
- How much was received as personal transfers?
- Which day had the highest debit amount?
- Show month-wise summary
- Compare fee income vs personal transfers"></textarea>
                <button id="execute-command" class="execute-btn">Execute Command</button>
            </div>
            
            <div class="quick-commands">
                <h4>Quick Commands:</h4>
                <div class="command-buttons">
                    <button class="quick-cmd-btn" data-cmd="admissions">Admissions by Month</button>
                    <button class="quick-cmd-btn" data-cmd="installments">Installments by Month</button>
                    <button class="quick-cmd-btn" data-cmd="fee-collection">Total Fee Collection</button>
                    <button class="quick-cmd-btn" data-cmd="personal-transfers">Personal Transfers</button>
                    <button class="quick-cmd-btn" data-cmd="fee-vs-transfers">Fee vs Transfers</button>
                    <button class="quick-cmd-btn" data-cmd="monthly-expenses">Monthly Expenses</button>
                    <button class="quick-cmd-btn" data-cmd="highest-debit">Highest Debit Day</button>
                    <button class="quick-cmd-btn" data-cmd="monthly-summary">Monthly Summary</button>
                    <button class="quick-cmd-btn" data-cmd="net-balance">Net Balance Trend</button>
                    <button class="quick-cmd-btn" data-cmd="dashboard">Complete Dashboard</button>
                </div>
            </div>
        </div>
        
        <div id="command-results" class="command-results"></div>
    `;
    
    // Add event listeners
    document.getElementById('execute-command').addEventListener('click', executeCommand);
    document.querySelectorAll('.quick-cmd-btn').forEach(btn => {
        btn.addEventListener('click', function() {
            executeQuickCommand(this.dataset.cmd);
        });
    });
}

// Execute user command
function executeCommand() {
    const commandInput = document.getElementById('command-input');
    const command = commandInput.value.toLowerCase().trim();
    
    if (!command) {
        alert('Please enter a command');
        return;
    }
    
    const resultsDiv = document.getElementById('command-results');
    resultsDiv.innerHTML = '<div class="loading">Processing command...</div>';
    
    // Parse and execute command
    setTimeout(() => {
        const result = parseAndExecuteCommand(command);
        resultsDiv.innerHTML = result;
    }, 500);
}

// Execute quick command
function executeQuickCommand(cmdType) {
    const resultsDiv = document.getElementById('command-results');
    resultsDiv.innerHTML = '<div class="loading">Processing command...</div>';
    
    setTimeout(() => {
        const result = executeSpecificCommand(cmdType);
        resultsDiv.innerHTML = result;
    }, 500);
}

// Parse and execute natural language commands
function parseAndExecuteCommand(command) {
    if (!excelData) {
        return '<div class="error-message"><p>Please upload and process data first</p></div>';
    }
    
    // Command matching logic
    if (command.includes('admission') && (command.includes('month') || command.includes('each month'))) {
        return executeSpecificCommand('admissions');
    }
    else if (command.includes('installment') && (command.includes('month') || command.includes('each month'))) {
        return executeSpecificCommand('installments');
    }
    else if (command.includes('total fee collection') || (command.includes('fee') && command.includes('total'))) {
        return executeSpecificCommand('fee-collection');
    }
    else if (command.includes('personal transfer') || command.includes('pooja') || command.includes('shrikant')) {
        return executeSpecificCommand('personal-transfers');
    }
    else if (command.includes('compare') && command.includes('fee') && command.includes('transfer')) {
        return executeSpecificCommand('fee-vs-transfers');
    }
    else if (command.includes('expense') && command.includes('month')) {
        return executeSpecificCommand('monthly-expenses');
    }
    else if (command.includes('highest debit') || command.includes('maximum debit')) {
        return executeSpecificCommand('highest-debit');
    }
    else if (command.includes('month-wise summary') || command.includes('monthly summary')) {
        return executeSpecificCommand('monthly-summary');
    }
    else if (command.includes('net balance') && command.includes('trend')) {
        return executeSpecificCommand('net-balance');
    }
    else if (command.includes('dashboard') || command.includes('complete analysis')) {
        return executeSpecificCommand('dashboard');
    }
    else {
        return `
            <div class="error-message">
                <p>Command not recognized. Try these examples:</p>
                <ul>
                    <li>"How many admissions happened in each month?"</li>
                    <li>"What is the total fee collection?"</li>
                    <li>"Show personal transfers"</li>
                    <li>"Which day had highest debit?"</li>
                    <li>"Show monthly summary"</li>
                </ul>
            </div>
        `;
    }
}

// Execute specific command types
function executeSpecificCommand(cmdType) {
    if (!excelData) {
        return '<div class="error-message"><p>Please upload and process data first</p></div>';
    }
    
    switch(cmdType) {
        case 'admissions':
            const admissionAnalysis = analyzeAdmissionsByMonth();
            return `<h4>🎓 Admissions Analysis</h4>${admissionAnalysis.html}`;
            
        case 'installments':
            const installmentAnalysis = analyzeInstallmentsByMonth();
            return `<h4>💰 Installments Analysis</h4>${installmentAnalysis.html}`;
            
        case 'fee-collection':
            return analyzeFeeCollection();
            
        case 'personal-transfers':
            return analyzePersonalTransfers();
            
        case 'fee-vs-transfers':
            return compareFeeVsTransfers();
            
        case 'monthly-expenses':
            return analyzeMonthlyExpenses();
            
        case 'highest-debit':
            return findHighestDebitDay();
            
        case 'monthly-summary':
            return generateMonthlySummary();
            
        case 'net-balance':
            return analyzeNetBalanceTrend();
            
        case 'dashboard':
            return generateCompleteDashboard();
            
        default:
            return '<div class="error-message"><p>Unknown command type</p></div>';
    }
}

// Analyze Fee Collection
function analyzeFeeCollection() {
    const admissionAnalysis = analyzeAdmissionsByMonth();
    const installmentAnalysis = analyzeInstallmentsByMonth();
    
    const totalAdmissions = Object.values(admissionAnalysis.data).reduce((sum, month) => sum + month.count, 0);
    const totalInstallments = Object.values(installmentAnalysis.data).reduce((sum, month) => sum + month.count, 0);
    
    const admissionAmount = totalAdmissions * 10000;
    const installmentAmount = totalInstallments * 7000;
    const totalFeeCollection = admissionAmount + installmentAmount;
    
    return `
        <h4>💰 Total Fee Collection Analysis</h4>
        <div class="fee-collection-summary">
            <div class="fee-cards">
                <div class="fee-card admission-fee">
                    <h3>₹${admissionAmount.toLocaleString('en-IN')}</h3>
                    <p>Admission Fees</p>
                    <small>${totalAdmissions} admissions × ₹10,000</small>
                </div>
                <div class="fee-card installment-fee">
                    <h3>₹${installmentAmount.toLocaleString('en-IN')}</h3>
                    <p>Installment Fees</p>
                    <small>${totalInstallments} installments × ₹7,000</small>
                </div>
                <div class="fee-card total-fee">
                    <h3>₹${totalFeeCollection.toLocaleString('en-IN')}</h3>
                    <p>Total Fee Collection</p>
                    <small>Admissions + Installments</small>
                </div>
            </div>
        </div>
    `;
}

// Analyze Personal Transfers
function analyzePersonalTransfers() {
    const columns = Object.keys(excelData[0]);
    const amountColumns = columns.filter(col => 
        col.toLowerCase().includes('amount') || 
        col.toLowerCase().includes('credit') ||
        col.toLowerCase().includes('fee') ||
        col.toLowerCase().includes('payment')
    );
    
    const descColumns = columns.filter(col => 
        col.toLowerCase().includes('desc') || 
        col.toLowerCase().includes('narration') ||
        col.toLowerCase().includes('particular') ||
        col.toLowerCase().includes('detail')
    );
    
    if (amountColumns.length === 0) {
        return '<div class="error-message"><p>Amount column not found</p></div>';
    }
    
    const amountCol = amountColumns[0];
    const descCol = descColumns.length > 0 ? descColumns[0] : Object.keys(excelData[0])[1];
    
    const transferNames = ['pooja', 'shrikant', 'nikhil', 'chandrakant', 'cash deposit'];
    const personalTransfers = {};
    let totalTransfers = 0;
    
    excelData.forEach((row, index) => {
        const amount = parseFloat(row[amountCol]);
        const description = (row[descCol] || '').toLowerCase();
        
        if (amount > 0) {
            transferNames.forEach(name => {
                if (description.includes(name)) {
                    if (!personalTransfers[name]) {
                        personalTransfers[name] = { amount: 0, count: 0, transactions: [] };
                    }
                    personalTransfers[name].amount += amount;
                    personalTransfers[name].count++;
                    personalTransfers[name].transactions.push({
                        amount: amount,
                        description: row[descCol],
                        row: index + 1
                    });
                    totalTransfers += amount;
                }
            });
        }
    });
    
    return `
        <h4>👥 Personal Transfers Analysis</h4>
        <div class="personal-transfers-summary">
            <div class="total-transfers">
                <h3>₹${totalTransfers.toLocaleString('en-IN')}</h3>
                <p>Total Personal Transfers</p>
            </div>
            
            <div class="person-wise-transfers">
                ${Object.keys(personalTransfers).map(person => {
                    const data = personalTransfers[person];
                    return `
                        <div class="person-card">
                            <h4>${person.charAt(0).toUpperCase() + person.slice(1)}</h4>
                            <div class="amount">₹${data.amount.toLocaleString('en-IN')}</div>
                            <p>${data.count} transactions</p>
                        </div>
                    `;
                }).join('')}
            </div>
        </div>
    `;
}

// Compare Fee vs Transfers
function compareFeeVsTransfers() {
    const feeAnalysis = analyzeFeeCollection();
    const transferAnalysis = analyzePersonalTransfers();
    
    // Extract totals (simplified for demo)
    const admissionAnalysis = analyzeAdmissionsByMonth();
    const installmentAnalysis = analyzeInstallmentsByMonth();
    
    const totalAdmissions = Object.values(admissionAnalysis.data).reduce((sum, month) => sum + month.count, 0);
    const totalInstallments = Object.values(installmentAnalysis.data).reduce((sum, month) => sum + month.count, 0);
    const totalFees = (totalAdmissions * 10000) + (totalInstallments * 7000);
    
    // Calculate personal transfers total
    const columns = Object.keys(excelData[0]);
    const amountCol = columns.find(col => 
        col.toLowerCase().includes('amount') || 
        col.toLowerCase().includes('credit')
    );
    
    let personalTransfersTotal = 0;
    if (amountCol) {
        const descCol = columns.find(col => 
            col.toLowerCase().includes('desc') || 
            col.toLowerCase().includes('narration')
        ) || Object.keys(excelData[0])[1];
        
        const transferNames = ['pooja', 'shrikant', 'nikhil', 'chandrakant', 'cash deposit'];
        
        excelData.forEach(row => {
            const amount = parseFloat(row[amountCol]);
            const description = (row[descCol] || '').toLowerCase();
            
            if (amount > 0) {
                transferNames.forEach(name => {
                    if (description.includes(name)) {
                        personalTransfersTotal += amount;
                    }
                });
            }
        });
    }
    
    return `
        <h4>⚖️ Fee Income vs Personal Transfers</h4>
        <div class="comparison-analysis">
            <div class="comparison-cards">
                <div class="comparison-card fee-income">
                    <h3>₹${totalFees.toLocaleString('en-IN')}</h3>
                    <p>Fee Income</p>
                    <small>Admissions + Installments</small>
                </div>
                <div class="comparison-card personal-income">
                    <h3>₹${personalTransfersTotal.toLocaleString('en-IN')}</h3>
                    <p>Personal Transfers</p>
                    <small>From known persons</small>
                </div>
                <div class="comparison-card ratio">
                    <h3>${personalTransfersTotal > 0 ? (totalFees / personalTransfersTotal).toFixed(1) : 'N/A'}:1</h3>
                    <p>Fee to Transfer Ratio</p>
                    <small>Fee income per transfer rupee</small>
                </div>
            </div>
            
            <div class="percentage-breakdown">
                <div class="percentage-bar">
                    <div class="fee-portion" style="width: ${totalFees / (totalFees + personalTransfersTotal) * 100}%"></div>
                    <div class="transfer-portion" style="width: ${personalTransfersTotal / (totalFees + personalTransfersTotal) * 100}%"></div>
                </div>
                <div class="percentage-labels">
                    <span>Fee Income: ${((totalFees / (totalFees + personalTransfersTotal)) * 100).toFixed(1)}%</span>
                    <span>Personal Transfers: ${((personalTransfersTotal / (totalFees + personalTransfersTotal)) * 100).toFixed(1)}%</span>
                </div>
            </div>
        </div>
    `;
}

// Analyze Monthly Expenses
function analyzeMonthlyExpenses() {
    const columns = Object.keys(excelData[0]);
    const debitColumns = columns.filter(col => 
        col.toLowerCase().includes('debit') || 
        col.toLowerCase().includes('withdrawal')
    );
    
    const dateColumns = columns.filter(col => 
        col.toLowerCase().includes('date') || 
        col.toLowerCase().includes('time')
    );
    
    if (debitColumns.length === 0 || dateColumns.length === 0) {
        return '<div class="error-message"><p>Debit or Date column not found</p></div>';
    }
    
    const debitCol = debitColumns[0];
    const dateCol = dateColumns[0];
    
    const monthlyExpenses = {};
    let totalExpenses = 0;
    
    excelData.forEach(row => {
        const debit = parseFloat(row[debitCol]);
        const dateValue = row[dateCol];
        
        if (debit > 0 && dateValue) {
            const date = new Date(dateValue);
            if (!isNaN(date.getTime())) {
                const monthKey = `${date.getFullYear()}-${(date.getMonth() + 1).toString().padStart(2, '0')}`;
                const monthName = date.toLocaleDateString('en-US', { month: 'long', year: 'numeric' });
                
                if (!monthlyExpenses[monthKey]) {
                    monthlyExpenses[monthKey] = { amount: 0, count: 0, monthName: monthName };
                }
                
                monthlyExpenses[monthKey].amount += debit;
                monthlyExpenses[monthKey].count++;
                totalExpenses += debit;
            }
        }
    });
    
    const sortedMonths = Object.keys(monthlyExpenses).sort();
    
    return `
        <h4>💸 Monthly Expenses Analysis</h4>
        <div class="monthly-expenses-summary">
            <div class="total-expenses">
                <h3>₹${totalExpenses.toLocaleString('en-IN')}</h3>
                <p>Total Expenses</p>
            </div>
            
            <div class="month-wise-expenses">
                ${sortedMonths.map(monthKey => {
                    const data = monthlyExpenses[monthKey];
                    return `
                        <div class="expense-month-card">
                            <h4>${data.monthName}</h4>
                            <div class="expense-amount">₹${data.amount.toLocaleString('en-IN')}</div>
                            <p>${data.count} transactions</p>
                        </div>
                    `;
                }).join('')}
            </div>
        </div>
    `;
}

// Find Highest Debit Day
function findHighestDebitDay() {
    const columns = Object.keys(excelData[0]);
    const debitColumns = columns.filter(col => 
        col.toLowerCase().includes('debit') || 
        col.toLowerCase().includes('withdrawal')
    );
    
    const dateColumns = columns.filter(col => 
        col.toLowerCase().includes('date') || 
        col.toLowerCase().includes('time')
    );
    
    if (debitColumns.length === 0 || dateColumns.length === 0) {
        return '<div class="error-message"><p>Debit or Date column not found</p></div>';
    }
    
    const debitCol = debitColumns[0];
    const dateCol = dateColumns[0];
    
    const dailyDebits = {};
    
    excelData.forEach((row, index) => {
        const debit = parseFloat(row[debitCol]);
        const dateValue = row[dateCol];
        
        if (debit > 0 && dateValue) {
            const date = new Date(dateValue);
            if (!isNaN(date.getTime())) {
                const dateKey = date.toISOString().split('T')[0];
                
                if (!dailyDebits[dateKey]) {
                    dailyDebits[dateKey] = { amount: 0, transactions: [] };
                }
                
                dailyDebits[dateKey].amount += debit;
                dailyDebits[dateKey].transactions.push({
                    amount: debit,
                    row: index + 1,
                    description: row[Object.keys(row)[1]] || 'N/A'
                });
            }
        }
    });
    
    // Find highest debit day
    let highestDay = null;
    let highestAmount = 0;
    
    Object.keys(dailyDebits).forEach(dateKey => {
        if (dailyDebits[dateKey].amount > highestAmount) {
            highestAmount = dailyDebits[dateKey].amount;
            highestDay = dateKey;
        }
    });
    
    if (!highestDay) {
        return '<div class="error-message"><p>No debit transactions found</p></div>';
    }
    
    const highestDayData = dailyDebits[highestDay];
    
    return `
        <h4>📉 Highest Debit Day Analysis</h4>
        <div class="highest-debit-summary">
            <div class="highest-day-card">
                <h3>₹${highestAmount.toLocaleString('en-IN')}</h3>
                <p>Highest Debit Amount</p>
                <small>Date: ${new Date(highestDay).toLocaleDateString('en-IN')}</small>
            </div>
            
            <div class="day-transactions">
                <h5>Transactions on ${new Date(highestDay).toLocaleDateString('en-IN')}:</h5>
                <table>
                    <thead>
                        <tr>
                            <th>Amount</th>
                            <th>Description</th>
                            <th>Row #</th>
                        </tr>
                    </thead>
                    <tbody>
                        ${highestDayData.transactions.map(txn => `
                            <tr>
                                <td>₹${txn.amount.toLocaleString('en-IN')}</td>
                                <td>${txn.description}</td>
                                <td>${txn.row}</td>
                            </tr>
                        `).join('')}
                    </tbody>
                </table>
            </div>
        </div>
    `;
}

// Generate Monthly Summary
function generateMonthlySummary() {
    return `
        <h4>📊 Complete Monthly Summary</h4>
        <div class="monthly-summary-container">
            ${executeSpecificCommand('admissions')}
            ${executeSpecificCommand('installments')}
            ${executeSpecificCommand('personal-transfers')}
            ${executeSpecificCommand('monthly-expenses')}
        </div>
    `;
}

// Analyze Net Balance Trend
function analyzeNetBalanceTrend() {
    const columns = Object.keys(excelData[0]);
    const creditColumns = columns.filter(col => 
        col.toLowerCase().includes('credit') || 
        col.toLowerCase().includes('deposit')
    );
    const debitColumns = columns.filter(col => 
        col.toLowerCase().includes('debit') || 
        col.toLowerCase().includes('withdrawal')
    );
    const dateColumns = columns.filter(col => 
        col.toLowerCase().includes('date') || 
        col.toLowerCase().includes('time')
    );
    
    if (creditColumns.length === 0 || debitColumns.length === 0 || dateColumns.length === 0) {
        return '<div class="error-message"><p>Required columns not found</p></div>';
    }
    
    const creditCol = creditColumns[0];
    const debitCol = debitColumns[0];
    const dateCol = dateColumns[0];
    
    const monthlyBalance = {};
    
    excelData.forEach(row => {
        const credit = parseFloat(row[creditCol]) || 0;
        const debit = parseFloat(row[debitCol]) || 0;
        const dateValue = row[dateCol];
        
        if (dateValue) {
            const date = new Date(dateValue);
            if (!isNaN(date.getTime())) {
                const monthKey = `${date.getFullYear()}-${(date.getMonth() + 1).toString().padStart(2, '0')}`;
                const monthName = date.toLocaleDateString('en-US', { month: 'long', year: 'numeric' });
                
                if (!monthlyBalance[monthKey]) {
                    monthlyBalance[monthKey] = { credits: 0, debits: 0, net: 0, monthName: monthName };
                }
                
                monthlyBalance[monthKey].credits += credit;
                monthlyBalance[monthKey].debits += debit;
                monthlyBalance[monthKey].net = monthlyBalance[monthKey].credits - monthlyBalance[monthKey].debits;
            }
        }
    });
    
    const sortedMonths = Object.keys(monthlyBalance).sort();
    
    return `
        <h4>📈 Net Balance Trend Analysis</h4>
        <div class="net-balance-summary">
            <div class="balance-trend">
                ${sortedMonths.map(monthKey => {
                    const data = monthlyBalance[monthKey];
                    const isPositive = data.net >= 0;
                    return `
                        <div class="balance-month-card ${isPositive ? 'positive' : 'negative'}">
                            <h4>${data.monthName}</h4>
                            <div class="net-amount ${isPositive ? 'profit' : 'loss'}">
                                ${isPositive ? '+' : ''}₹${data.net.toLocaleString('en-IN')}
                            </div>
                            <div class="breakdown">
                                <small>Credits: ₹${data.credits.toLocaleString('en-IN')}</small>
                                <small>Debits: ₹${data.debits.toLocaleString('en-IN')}</small>
                            </div>
                        </div>
                    `;
                }).join('')}
            </div>
        </div>
    `;
}

// Generate Complete Dashboard
function generateCompleteDashboard() {
    return `
        <h4>🏆 Complete Bank Statement Dashboard</h4>
        <div class="complete-dashboard">
            ${executeSpecificCommand('fee-collection')}
            ${executeSpecificCommand('fee-vs-transfers')}
            ${executeSpecificCommand('monthly-expenses')}
            ${executeSpecificCommand('highest-debit')}
            ${executeSpecificCommand('net-balance')}
        </div>
    `;
}

function showGroupByOptions() {
    document.getElementById('results-area').innerHTML = '<h3>📊 Group By Options</h3><p>Coming soon...</p>';
}

function showChartOptions() {
    document.getElementById('results-area').innerHTML = '<h3>📉 Chart Options</h3><p>Coming soon...</p>';
}

function showCalculationOptions() {
    document.getElementById('results-area').innerHTML = '<h3>🧮 Calculation Options</h3><p>Coming soon...</p>';
}

function showExportOptions() {
    document.getElementById('results-area').innerHTML = '<h3>💾 Export Options</h3><p>Coming soon...</p>';
}