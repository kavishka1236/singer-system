// Database setup using Dexie.js
const db = new Dexie("SingerArrearsDB_v7");
db.version(7).stores({ // Bumped version for schema changes
    f249: 'accountNo, customerName, productCode, mobileNo',
    issues: 'accountNo, issueAmount, date',
    arrears: 'accountNo, arrearsAmount, date',
    payments: '++id, accountNo, amount, date, paymentType',
    reminders: '++id, accountNo, callDate, entryDate, addedBy, notes, status',
    activityLog: '++id, user, action, timestamp'
});

// App State
let currentUser = null; // 'manager' or 'assistant'

// DOM Elements
const loginContainer = document.getElementById('login-container');
const appContainer = document.getElementById('app-container');
const loginForm = document.getElementById('login-form');
const navAssistant = document.getElementById('nav-assistant');
const navManager = document.getElementById('nav-manager');
const logoutBtn = document.getElementById('logout-btn');
const pageTitle = document.getElementById('page-title');

// Startup formatting
document.getElementById('current-date').textContent = new Date().toLocaleDateString('en-US', { weekday: 'long', year: 'numeric', month: 'long', day: 'numeric' });

// Setup Navigation
function setupNavigation() {
    const navItems = document.querySelectorAll('.nav-links li');
    navItems.forEach(item => {
        item.addEventListener('click', (e) => {
            // Remove active classes
            navItems.forEach(nav => nav.classList.remove('active'));
            item.classList.add('active');
            
            // Hide all sections
            document.querySelectorAll('.view-section').forEach(sec => sec.classList.add('hidden'));
            
            // Show target
            const targetId = item.getAttribute('data-target');
            document.getElementById(targetId).classList.remove('hidden');
            
            // Set Title
            pageTitle.textContent = item.innerText;

            // Load specific data based on tab
            loadDataForView(targetId);
        });
    });
}

function loadDataForView(viewId) {
    if(viewId === 'assistant-summary') loadAssistantSummary();
    if(viewId === 'assistant-accounts') loadAccountsList();
    if(viewId === 'assistant-reminders') loadReminders();
    if(viewId === 'assistant-paid-accounts') loadPaidAccounts();
    if(viewId === 'assistant-calendar') loadCalendarData();
    if(viewId === 'manager-summary') loadManagerSummary();
    if(viewId === 'manager-activity') loadActivityLog();
    if(viewId === 'manager-master-records') loadMasterRecords();
    if(viewId === 'manager-settings') { /* No dynamic load needed */ }
}

// Login
loginForm.addEventListener('submit', (e) => {
    e.preventDefault();
    const user = document.getElementById('username').value.toLowerCase().trim();
    const pass = document.getElementById('password').value;
    
    if((user === 'manager' && pass === '123') || (user === 'assistant' && pass === '123')) {
        currentUser = user;
        loginContainer.classList.add('hidden');
        appContainer.classList.remove('hidden');
        document.getElementById('nav-user-role').textContent = user.toUpperCase();
        
        setupNavigation();
        initDashboard();
        showToast(`Welcome back, ${user}`, 'success');
    } else {
        showToast('Invalid credentials', 'error');
    }
});

// Logout
logoutBtn.addEventListener('click', () => {
    currentUser = null;
    appContainer.classList.add('hidden');
    loginContainer.classList.remove('hidden');
    document.getElementById('username').value = '';
    document.getElementById('password').value = '';
});

// Init Dashboard
function initDashboard() {
    if(currentUser === 'assistant') {
        navAssistant.classList.remove('hidden');
        navManager.classList.add('hidden');
        document.querySelector('[data-target="assistant-summary"]').click();
    } else {
        navAssistant.classList.add('hidden');
        navManager.classList.remove('hidden');
        document.querySelector('[data-target="manager-summary"]').click();
    }
}

// Log Activity
async function logActivity(actionDesc) {
    if(!currentUser) return;
    await db.activityLog.add({
        user: currentUser,
        action: actionDesc,
        timestamp: new Date().toISOString()
    });
}

// Toast
function showToast(msg, type='info') {
    const toast = document.getElementById('toast');
    document.getElementById('toast-message').textContent = msg;
    
    toast.style.borderLeftColor = type === 'error' ? 'var(--danger)' : (type === 'success' ? 'var(--success)' : 'var(--primary)');
    
    toast.classList.remove('hidden');
    setTimeout(() => {
        toast.classList.add('hidden');
    }, 3000);
}

// --------- ASSISTANT FUNCTIONS ---------

function getColVal(row, possibleNames) {
    const keys = Object.keys(row);
    const normalizedPossible = possibleNames.map(p => p.toUpperCase().replace(/[^A-Z0-9]/g, ''));
    
    // Priority 1: Exact Cleaned Match
    for (let pClean of normalizedPossible) {
        for (let key of keys) {
            const cleanKey = key.toUpperCase().replace(/[^A-Z0-9]/g, '');
            if (cleanKey === pClean) return row[key];
        }
    }
    
    // Priority 2: Partial Match (only as fallback)
    for (let pClean of normalizedPossible) {
        if (pClean.length < 3) continue; // Skip very short codes for partial matching
        for (let key of keys) {
            const cleanKey = key.toUpperCase().replace(/[^A-Z0-9]/g, '');
            if (cleanKey.includes(pClean)) return row[key];
        }
    }
    return undefined;
}

function cleanAmount(val) {
    if (val === undefined || val === null) return 0;
    const s = val.toString().replace(/Rs\.?|\s|,/gi, '');
    const n = parseFloat(s);
    return isNaN(n) ? 0 : n;
}

function cleanAcc(val) {
    if (!val) return '';
    return val.toString().replace(/\s/g, '').toUpperCase();
}

// Handle Excel Upload
async function processAllFiles() {
    const f249File = document.getElementById('file-f249').files[0];
    const issuesFile = document.getElementById('file-issues').files[0];
    const arrearsFile = document.getElementById('file-arrears').files[0];

    if(!f249File && !issuesFile && !arrearsFile) {
        showToast('Please select at least one file to upload.', 'error');
        return;
    }

    if(f249File) await processSingleFile('f249', f249File, 'file-f249');
    if(issuesFile) await processSingleFile('issues', issuesFile, 'file-issues');
    if(arrearsFile) await processSingleFile('arrears', arrearsFile, 'file-arrears');
}

function processSingleFile(type, file, inputId) {
    return new Promise((resolve) => {
        const reader = new FileReader();
        reader.onload = async function(e) {
            try {
                const data = new Uint8Array(e.target.result);
                const workbook = XLSX.read(data, {type: 'array'});
                const firstSheetName = workbook.SheetNames[0];
                const worksheet = workbook.Sheets[firstSheetName];
                const jsonData = XLSX.utils.sheet_to_json(worksheet);
                
                await processUploadedData(type, jsonData);
                
                // Clear UI
                const fileInput = document.getElementById(inputId);
                fileInput.value = '';
                fileInput.parentElement.querySelector('span').textContent = "Browse or Drag & Drop File";
                
                resolve();
            } catch(err) {
                console.error("File Parse Error for " + type + ": ", err);
                showToast(`Error parsing ${type} file. Check format.`, 'error');
                resolve(); // resolve anyway
            }
        };
        reader.readAsArrayBuffer(file);
    });
}

// Update file label UI when selected
document.querySelectorAll('input[type="file"]').forEach(input => {
    input.addEventListener('change', function(e) {
        if(this.files && this.files[0]) {
            this.parentElement.querySelector('span').textContent = this.files[0].name;
            this.parentElement.style.borderColor = "var(--primary)";
            this.parentElement.style.background = "#EEF2FF";
        }
    });
});

// Setup Drag & Drop Handlers
document.querySelectorAll('.file-drop-zone').forEach(zone => {
    zone.addEventListener('dragover', e => {
        e.preventDefault();
        zone.style.borderColor = "var(--primary)";
        zone.style.background = "#EEF2FF";
    });
    zone.addEventListener('dragleave', e => {
        e.preventDefault();
        zone.style.borderColor = "";
        zone.style.background = "";
    });
    zone.addEventListener('drop', e => {
        e.preventDefault();
        const input = zone.querySelector('input[type="file"]');
        if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
            input.files = e.dataTransfer.files;
            input.dispatchEvent(new Event('change'));
        }
    });
});

async function processUploadedData(type, data) {
    let count = 0;
    if(type === 'f249') {
        const records = data.map(row => ({
            accountNo: cleanAcc(getColVal(row, ['ORIGINAL_ACC_NO', 'ORIGINAL_ACC', 'ORIGINAL_ACCT_NO', 'ORIGINALACCTNO', 'ACCOUNTNO', 'AGREEMENTNO']) || Object.values(row)[0]),
            customerName: getColVal(row, ['CUST_NAME', 'NAME', 'CUSTOMER']) || 'Unknown',
            productCode: getColVal(row, ['PRODUCT_CODE', 'PRODUCT']) || '-',
            hirePrice: cleanAmount(getColVal(row, ['HIRE_PRICE', 'HP_PRICE', 'HIREPRICE', 'HIREPRC', 'HP_VALUE', 'HIRE_VAL', 'TOTAL_HP', 'TOTAL_HIRE_PRICE'])),
            outstandingAmount: cleanAmount(getColVal(row, ['ACT_OUT', 'ACT_OUT_BAL', 'OUTSTANDING', 'BALANCE'])),
            monthlyPay: cleanAmount(getColVal(row, ['MONTHLY_PAY', 'MONTHLY'])),
            currMthColl: cleanAmount(getColVal(row, ['CURR_MTH_COLL', 'CURRENT'])),
            mobileNo: (getColVal(row, ['MOBILE_NO', 'MOBILE', 'PHONE']) || '').toString()
        })).filter(r => r.accountNo);
        
        await db.f249.bulkPut(records);
        count = records.length;
        logActivity(`Uploaded F249 file with ${count} records`);
    } 
    else if(type === 'issues') {
        // Group and sum issues
        const issueMap = new Map();
        data.forEach(row => {
            const acc = cleanAcc(getColVal(row, ['ORIGINAL_ACC_NO', 'ORIGINAL_ACC', 'ORIGINAL_ACCT_NO', 'ORIGINALACCTNO', 'ACCOUNTNO', 'AGREEMENTNO']) || Object.values(row)[0]);
            const amt = cleanAmount(getColVal(row, ['AMOUNT', 'ISSUE_AMOUNT', 'ISSUEAMOUNT']));
            if(acc) {
                if(issueMap.has(acc)) {
                    issueMap.set(acc, issueMap.get(acc) + amt);
                } else {
                    issueMap.set(acc, amt);
                }
            }
        });

        const records = Array.from(issueMap.entries()).map(([acc, amt]) => ({
            accountNo: acc,
            issueAmount: amt,
            date: new Date().toISOString()
        }));
        
        await db.issues.bulkPut(records);
        count = records.length;
        logActivity(`Uploaded Issue Tracker file with ${count} unique accounts`);
    }
    else if(type === 'arrears') {
        // Group and sum arrears
        const arrearsMap = new Map();
        data.forEach(row => {
            const acc = cleanAcc(getColVal(row, ['ORI_AC', 'ORIGINAL_ACC_NO', 'ORIGINAL_ACC', 'ORIGINAL_ACCT_NO', 'ORIGINALACCTNO', 'ACCOUNTNO', 'AGREEMENTNO']) || Object.values(row)[0]);
            const amt = cleanAmount(getColVal(row, ['ARR_AM', 'ARREARS_AMOUNT', 'ARREARSAMOUNT', 'ARREARS', 'AMOUNT']));
            if(acc) {
                if(arrearsMap.has(acc)) {
                    arrearsMap.set(acc, arrearsMap.get(acc) + amt);
                } else {
                    arrearsMap.set(acc, amt);
                }
            }
        });

        const records = Array.from(arrearsMap.entries()).map(([acc, amt]) => ({
            accountNo: acc,
            arrearsAmount: amt,
            date: new Date().toISOString()
        }));
        
        await db.arrears.bulkPut(records);
        count = records.length;
        logActivity(`Uploaded Arrears list with ${count} unique accounts`);
    }

    showToast(`Successfully processed ${count} unique accounts for ${type.toUpperCase()}!`, 'success');
    loadAssistantSummary();
    triggerAutoSync();
}

async function loadAssistantSummary() {
    const totalAccounts = await db.f249.count();
    const arrearsList = await db.arrears.toArray();
    
    let totalArrearsValue = 0;
    let uniqueArrears = new Set();
    arrearsList.forEach(a => {
        totalArrearsValue += a.arrearsAmount;
        uniqueArrears.add(a.accountNo);
    });

    const issuesList = await db.issues.toArray();
    let issueKeys = new Set();
    
    let totalIssueOutAmount = 0;
    issuesList.forEach(i => {
        issueKeys.add(i.accountNo);
        totalIssueOutAmount += i.issueAmount || 0;
    });

    document.getElementById('ast-f249-count').textContent = totalAccounts;
    document.getElementById('ast-arrears-count').textContent = uniqueArrears.size;
    document.getElementById('ast-recovered').textContent = `Amount: Rs. ${Math.round(totalArrearsValue).toLocaleString()}`;
    
    if (document.getElementById('ast-issue-count')) {
        document.getElementById('ast-issue-count').textContent = issueKeys.size;
        document.getElementById('ast-issue-amount').textContent = `Out Bal: Rs. ${Math.round(totalIssueOutAmount).toLocaleString()}`;
    }

    // New Collection Summary Logic
    const allF249 = await db.f249.toArray();
    const paymentsList = await db.payments.toArray();

    let totalCollectionTarget = 0;
    allF249.forEach(acc => totalCollectionTarget += (acc.monthlyPay || 0));

    let totalCollectedToday = 0;
    let arrearsCollectedAmt = 0;
    let issueCollectedAmt = 0;

    paymentsList.forEach(p => {
        totalCollectedToday += (p.amount || 0);
        arrearsCollectedAmt += (p.arrearsCollected || 0);
        issueCollectedAmt += (p.issueCollected || 0);
    });

    if (document.getElementById('ast-total-collection-target')) {
        document.getElementById('ast-total-collection-target').textContent = `Rs. ${Math.round(totalCollectionTarget).toLocaleString()}`;
        document.getElementById('ast-total-collected').textContent = `Collected: Rs. ${Math.round(totalCollectedToday).toLocaleString()}`;
    }

    if (document.getElementById('ast-arrears-collected')) {
        document.getElementById('ast-arrears-collected').textContent = `Collected: Rs. ${Math.round(arrearsCollectedAmt).toLocaleString()}`;
    }
    if (document.getElementById('ast-issue-collected')) {
        document.getElementById('ast-issue-collected').textContent = `Collected: Rs. ${Math.round(issueCollectedAmt).toLocaleString()}`;
    }
}

async function clearAllData() {
    if(confirm("Are you sure you want to clear ALL uploaded data, settlement history, and reminders? This action cannot be undone.")) {
        // Clear all tables
        await db.f249.clear();
        await db.issues.clear();
        await db.arrears.clear();
        await db.payments.clear();
        await db.reminders.clear();
        
        // Explicitly reset Dashboard UI to zero manually (Immediate visual feedback)
        const uiElementsToReset = [
            'ast-f249-count', 'ast-arrears-count', 'ast-issue-count', 'mgr-total-accounts', 
            'mgr-arrears-count-total', 'mgr-issue-count-total', 'mgr-count-both', 
            'mgr-count-issues', 'mgr-count-arrears', 'mgr-count-normal', 'mgr-calling-progress'
        ];
        uiElementsToReset.forEach(id => {
            const el = document.getElementById(id);
            if(el) el.textContent = '0';
        });

        const currencyElements = [
            'ast-recovered', 'ast-arrears-collected', 'ast-issue-amount', 'ast-issue-collected',
            'ast-total-collection-target', 'ast-total-collected', 'mgr-arrears-total-amount',
            'mgr-arrears-collected-total', 'mgr-issue-total-amount', 'mgr-issue-collected-total',
            'mgr-total-collection-target', 'mgr-total-collected-amount', 'mgr-val-both',
            'mgr-val-issues', 'mgr-val-arrears', 'mgr-val-normal'
        ];
        currencyElements.forEach(id => {
            const el = document.getElementById(id);
            if(el) {
                if(id.includes('collected') || id.includes('amount') || id.includes('Bal')) {
                    el.textContent = id.includes('collected') ? 'Collected: Rs. 0' : (id.includes('Out') ? 'Out Bal: Rs. 0' : 'Amount: Rs. 0');
                } else {
                    el.textContent = 'Rs. 0';
                }
            }
        });

        if(document.getElementById('mgr-target-percent')) document.getElementById('mgr-target-percent').textContent = '0%';
        if(document.getElementById('mgr-progress-fill')) document.getElementById('mgr-progress-fill').style.width = '0%';
        if(document.getElementById('mgr-calling-fill')) document.getElementById('mgr-calling-fill').style.width = '0%';
        if(document.getElementById('mgr-target-desc')) document.getElementById('mgr-target-desc').textContent = 'Target: Rs. 0 | Collected: Rs. 0';

        showToast("All data successfully cleared! Please refresh the page if you notice any old data.", "success");
        
        document.getElementById('account-details-view').classList.add('hidden');
        await loadAccountsList();
        await loadAssistantSummary();
        await loadManagerSummary();
        await logActivity("Cleared all system data");
    }
}

// Account Search & Display
async function performAccountSearch() {
    const rawTerm = document.getElementById('account-search-input').value.trim();
    if(!rawTerm) return;

    const cleanedTerm = cleanAcc(rawTerm);
    
    // 1. Try exact account number search
    let f249Record = await db.f249.get(cleanedTerm);
    
    // 2. If not found, try searching by name (natural search)
    if (!f249Record) {
        f249Record = await db.f249.where('customerName').equalsIgnoreCase(rawTerm).first() ||
                     await db.f249.where('customerName').startsWithIgnoreCase(rawTerm).first();
    }
    
    if(f249Record) {
        displayAccountDetails(f249Record.accountNo);
    } else {
        // 3. Fallback: Check arrears table directly
        const arr = await db.arrears.get(cleanedTerm);
        if(arr) {
            displayAccountDetails(cleanedTerm);
        } else {
            showToast('Account or Customer not found.', 'error');
        }
    }
}

document.getElementById('btn-search-account').addEventListener('click', performAccountSearch);

document.getElementById('account-search-input').addEventListener('keypress', (e) => {
    if (e.key === 'Enter') performAccountSearch();
});

async function displayAccountDetails(accountNo) {
    const accView = document.getElementById('account-details-view');
    accView.classList.remove('hidden');

    const basic = await db.f249.get(accountNo) || { customerName: 'Data Not from F249', outstandingAmount: 0, productCode: '-', monthlyPay: 0, currMthColl: 0, mobileNo: '-' };
    const arrears = await db.arrears.get(accountNo);
    const issues = await db.issues.get(accountNo);
    const remarks = await db.reminders.where('accountNo').equals(accountNo).toArray();

    document.getElementById('acc-name').textContent = basic.customerName;
    document.getElementById('acc-no').textContent = accountNo;
    document.getElementById('acc-product').textContent = basic.productCode;
    
    const hp = basic.hirePrice || 0;
    const out = basic.outstandingAmount || 0;
    
    document.getElementById('acc-hire-price').textContent = hp > 0 ? `Rs. ${hp.toLocaleString()}` : 'Not in F249 (Re-upload required)';
    document.getElementById('acc-outstanding').textContent = `Rs. ${out.toLocaleString()}`;
    
    // Calculate Total Paid: Hire Price - ACT_OUT
    if (hp > 0) {
        const totalPaidVal = hp - out;
        document.getElementById('acc-total-paid').textContent = `Rs. ${totalPaidVal.toLocaleString()}`;
    } else {
        document.getElementById('acc-total-paid').textContent = 'N/A';
    }

    document.getElementById('acc-monthly').textContent = `Rs. ${(basic.monthlyPay||0).toLocaleString()}`;
    document.getElementById('acc-currmth').textContent = `Rs. ${(basic.currMthColl||0).toLocaleString()}`;
    document.getElementById('acc-mobile').textContent = basic.mobileNo;
    
    document.getElementById('acc-arrears-amt').textContent = arrears ? `Rs. ${arrears.arrearsAmount.toLocaleString()}` : 'No Arrears Data';

    if(document.getElementById('acc-issues-amt')) {
        document.getElementById('acc-issues-amt').textContent = issues ? `Rs. ${issues.issueAmount.toLocaleString()}` : 'No Issue Data';
    }

    const remarksContainer = document.getElementById('acc-issues-list');
    if (remarksContainer) {
        remarksContainer.innerHTML = '';
        if (remarks.length === 0) {
            remarksContainer.innerHTML = '<li>No remarks found.</li>';
        } else {
            remarks.forEach(r => {
                const li = document.createElement('li');
                li.style.padding = "10px";
                li.style.borderBottom = "1px solid #eee";
                li.innerHTML = `
                    <div style="display:flex; justify-content:space-between; margin-bottom:4px;">
                        <span class="badge" style="background:#EEF2FF; color:#4F46E5;">By: ${r.addedBy}</span>
                        <small class="text-muted">Entered: ${r.entryDate}</small>
                    </div>
                    <p style="margin-bottom:4px;">${r.notes}</p>
                    <small style="color:var(--warning); font-weight:600;">Promised Call Date: ${r.callDate}</small>
                `;
                remarksContainer.appendChild(li);
            });
        }
    }
}

async function loadAccountsList() {
    const tbody = document.querySelector('#accounts-table tbody');
    tbody.innerHTML = '';
    
    const filter = document.getElementById('account-filter-select') ? document.getElementById('account-filter-select').value : 'all';
    let accountKeys = new Set();
    
    if (filter === 'all') {
        const f249Keys = await db.f249.orderBy('accountNo').limit(200).keys();
        f249Keys.forEach(k => accountKeys.add(k));
    } else if (filter === 'arrears') {
        const arrKeys = await db.arrears.orderBy('accountNo').keys();
        const isKeys = await db.issues.orderBy('accountNo').keys();
        const isSet = new Set(isKeys);
        arrKeys.forEach(k => {
            if (!isSet.has(k)) accountKeys.add(k);
        });
    } else if (filter === 'issues') {
        const isKeys = await db.issues.orderBy('accountNo').keys();
        const arrKeys = await db.arrears.orderBy('accountNo').keys();
        const arrSet = new Set(arrKeys);
        isKeys.forEach(k => {
            if (!arrSet.has(k)) accountKeys.add(k);
        });
    } else if (filter === 'both') {
        const arrKeys = await db.arrears.orderBy('accountNo').keys();
        const isKeys = await db.issues.orderBy('accountNo').keys();
        const isSet = new Set(isKeys);
        arrKeys.forEach(k => {
            if (isSet.has(k)) accountKeys.add(k);
        });
    } else if (filter === 'normal') {
        const f249Keys = await db.f249.orderBy('accountNo').keys();
        const arrKeys = await db.arrears.orderBy('accountNo').keys();
        const isKeys = await db.issues.orderBy('accountNo').keys();
        const probSet = new Set([...arrKeys, ...isKeys]);
        f249Keys.forEach(k => {
            if (!probSet.has(k)) accountKeys.add(k);
        });
    }
    
    const renderKeys = Array.from(accountKeys).slice(0, 500); // Increased limit slightly
    const seenNormalized = new Set();
    
    for(let key of renderKeys) {
        const norm = cleanAcc(key);
        if (seenNormalized.has(norm)) continue;
        seenNormalized.add(norm);

        let acc = await db.f249.get(key) || { 
            accountNo: key, 
            customerName: '-', 
            productCode: '-', 
            outstandingAmount: 0, 
            mobileNo: '-' 
        };
        
        const ar = await db.arrears.get(key);
        const issues = await db.issues.get(key);
        const hasIssue = !!issues;
        
        let rowClass = "";
        let colorStyle = "";
        
        if (hasIssue && ar) {
            colorStyle = "background-color: #FED7AA;"; // Light Orange (BOTH Issue and Arrears)
        } else if (hasIssue) {
            colorStyle = "background-color: #FEE2E2;"; // Light Red (Issues Only)
        } else if (ar) {
            colorStyle = "background-color: #FEF3C7;"; // Light Yellow (Arrears Only)
        }

        const tr = document.createElement('tr');
        if (colorStyle) tr.style = colorStyle;
        
        tr.innerHTML = `
            <td style="cursor:pointer; color:var(--primary);" onclick="displayAccountDetails('${acc.accountNo}')"><strong>${acc.accountNo}</strong></td>
            <td>${acc.customerName}</td>
            <td>${acc.productCode || '-'}</td>
            <td>Rs. ${Math.round(acc.outstandingAmount || 0).toLocaleString()}</td>
            <td>Rs. ${Math.round(acc.monthlyPay || 0).toLocaleString()}</td>
            <td>Rs. ${Math.round(acc.currMthColl || 0).toLocaleString()}</td>
            <td>${ar ? 'Rs. ' + Math.round(ar.arrearsAmount).toLocaleString() : '-'}</td>
            <td><span class="badge" style="${hasIssue ? 'background:#EF4444;color:white;' : 'background:white;'}">${hasIssue ? 'Rs. ' + Math.round(issues.issueAmount).toLocaleString() : 'No'}</span></td>
            <td>${acc.mobileNo || '-'}</td>
            <td><button class="btn-secondary" style="background: white;" onclick="displayAccountDetails('${acc.accountNo}')">View</button></td>
        `;
        tbody.appendChild(tr);
    }
}

// Reminders
function openReminderModal() {
    const accNo = document.getElementById('acc-no').textContent;
    if(!accNo || accNo === 'ACC12345') {
        showToast('Please search and select an account first.', 'error');
        return;
    }
    
    // Set current date automatically and make it unchangeable (auto-filled)
    const today = new Date().toISOString().split('T')[0];
    document.getElementById('rem-entry-date').value = today;
    
    document.getElementById('rem-acc-no').value = accNo;
    document.getElementById('rem-notes').value = ''; // clear previous notes
    document.getElementById('reminder-modal').classList.remove('hidden');
}

function closeReminderModal() {
    document.getElementById('reminder-modal').classList.add('hidden');
}

async function saveReminder() {
    const accNo = document.getElementById('rem-acc-no').value;
    const date = document.getElementById('rem-date').value;
    const notes = document.getElementById('rem-notes').value;

    if(!date) { showToast('Please select a date', 'error'); return; }

    const reminderData = {
        accountNo: accNo,
        callDate: date,
        entryDate: new Date().toISOString().split('T')[0],
        addedBy: currentUser,
        notes: notes,
        status: 'pending'
    };
    await db.reminders.add(reminderData);
    logActivity(`Added reminder for account ${accNo}`);
    closeReminderModal();
    showToast("Reminder saved!", "success");
    triggerAutoSync();
    displayAccountDetails(accNo);
}

async function sendWhatsAppMessage() {
    const accountNo = document.getElementById('acc-no').textContent;
    if(!accountNo || accountNo === 'ACC12345') {
        showToast('Select an account first', 'error');
        return;
    }

    const basic = await db.f249.get(accountNo);
    const arrears = await db.arrears.get(accountNo);
    const latestReminder = await db.reminders.where('accountNo').equals(accountNo).last();

    if(!basic || !basic.mobileNo) {
        showToast('No mobile number found for this account', 'error');
        return;
    }

    // Format mobile number (remove spaces, lead with 94 if needed)
    let phone = (basic.mobileNo || '').toString().replace(/[^0-9]/g, '');
    if(phone.length === 9) phone = '94' + phone;
    else if(phone.length === 10 && phone.startsWith('0')) phone = '94' + phone.substring(1);

    const today = new Date().toLocaleDateString();
    const promisedDate = latestReminder ? latestReminder.callDate : 'Not Set';
    const arrearsAmt = arrears ? `Rs. ${Math.round(arrears.arrearsAmount).toLocaleString()}` : 'Rs. 0';
    const totalOut = basic ? `Rs. ${Math.round(basic.outstandingAmount).toLocaleString()}` : 'Rs. 0';

    const message = `*Singer Arrears Reminder*
    
Customer: ${basic.customerName}
Account No: ${accountNo}
Total Outstanding: ${totalOut}
Arrears Amount: ${arrearsAmt}

Calling Date: ${today}
Promised Pay Date: ${promisedDate}

Please settle your arrears as soon as possible. Thank you.`;

    const encodedMsg = encodeURIComponent(message);
    const whatsappUrl = `https://web.whatsapp.com/send?phone=${phone}&text=${encodedMsg}`;
    
    window.open(whatsappUrl, '_blank');
    logActivity(`Generated WhatsApp message for ${accountNo}`);
}

async function markAsPaid() {
    const accountNo = document.getElementById('acc-no').textContent;
    if(!accountNo || accountNo === 'ACC12345') return;

    if(confirm(`Are you sure you want to mark Account ${accountNo} as PAID? This will remove it from Arrears and Issue lists.`)) {
        const basic = await db.f249.get(accountNo);
        const arrears = await db.arrears.get(accountNo);
        const issues = await db.issues.get(accountNo);
        
        const monthlyAmt = basic ? (basic.monthlyPay || 0) : 0;
        const arrAmt = arrears ? (arrears.arrearsAmount || 0) : 0;
        const issAmt = issues ? (issues.issueAmount || 0) : 0;
        
        let type = 'normal';
        if(arrears && issues) type = 'both';
        else if(arrears) type = 'arrears';
        else if(issues) type = 'issue';

        await db.payments.add({
            accountNo: accountNo,
            amount: monthlyAmt, // Standard monthly pay
            arrearsCollected: arrAmt, // Actual arrears settled
            issueCollected: issAmt,   // Actual issue amount settled
            paymentType: type,
            date: new Date().toISOString()
        });

        await db.arrears.delete(accountNo);
        await db.issues.delete(accountNo);
        
        logActivity(`Marked account ${accountNo} as PAID`);
        showToast(`Account ${accountNo} marked as Paid!`, 'success');
        triggerAutoSync();
        
        // Refresh and Hide details
        displayAccountDetails(accountNo); // Refresh the view to show no arrears
        loadAccountsList();
        loadAssistantSummary();
        loadPaidAccounts();
    }
}

async function loadReminders() {
    const today = new Date();
    today.setHours(0,0,0,0);
    const tbody = document.querySelector('#reminders-table tbody');
    if(!tbody) return;
    tbody.innerHTML = '';

    const allReminders = await db.reminders.reverse().toArray();
    
    // Filter logic: show if promised date is within 2 days or overdue
    const reminders = allReminders.filter(rem => {
        if(rem.status === 'completed') return true; 
        
        const promised = new Date(rem.callDate);
        promised.setHours(0,0,0,0);
        
        const diffTime = promised - today;
        const diffDays = Math.ceil(diffTime / (1000 * 60 * 60 * 24));
        
        return diffDays <= 2; // Show if 2 days away, today, or overdue
    });

    reminders.forEach(rem => {
        const tr = document.createElement('tr');
        if (rem.status === 'completed') tr.style.opacity = '0.7';

        tr.innerHTML = `
            <td style="white-space:nowrap;">${rem.entryDate}</td>
            <td style="white-space:nowrap;"><strong>${rem.callDate}</strong></td>
            <td style="cursor:pointer; color:var(--primary); font-weight:600;" onclick="document.querySelector('[data-target=assistant-accounts]').click(); displayAccountDetails('${rem.accountNo}')">
                <u>${rem.accountNo}</u>
            </td>
            <td>${rem.notes} <small class="text-muted">(${rem.addedBy})</small></td>
            <td>
                <span class="badge" style="background:${rem.status==='completed'?'#D1FAE5':'#FEF3C7'}; color:${rem.status==='completed'?'#065F46':'#92400E'}">
                ${rem.status}
                </span>
            </td>
            <td>
                ${rem.status === 'pending' ? `<button class="btn-success" onclick="markReminderDone(${rem.id})"><i class="fas fa-check"></i> Done</button>` : ''}
            </td>
        `;
        tbody.appendChild(tr);
    });
}

async function loadPaidAccounts() {
    const tbody = document.querySelector('#paid-accounts-table tbody');
    tbody.innerHTML = '';
    
    // Fetch newest payments first
    const payments = await db.payments.reverse().toArray();
    
    for (let p of payments) {
        const basic = await db.f249.get(p.accountNo) || { customerName: 'Unknown' };
        const d = new Date(p.date).toLocaleString();
        
        const tr = document.createElement('tr');
        tr.innerHTML = `
            <td>${d}</td>
            <td style="cursor:pointer; color:var(--primary);" onclick="document.querySelector('[data-target=assistant-accounts]').click(); displayAccountDetails('${p.accountNo}')">
                <u>${p.accountNo}</u>
            </td>
            <td>${basic.customerName}</td>
            <td class="text-success"><strong>Rs. ${Math.round(p.amount).toLocaleString()}</strong></td>
            <td><button class="btn-secondary" onclick="displayAccountDetails('${p.accountNo}')">View</button></td>
        `;
        tbody.appendChild(tr);
    }
}

async function clearPaidHistory() {
    if(confirm("Are you sure you want to clear all settlement history? This will reset the collection amounts on the dashboard.")) {
        await db.payments.clear();
        loadPaidAccounts();
        loadAssistantSummary();
        loadManagerSummary();
        showToast("Settlement history cleared.", "success");
        triggerAutoSync();
    }
}

async function markReminderDone(id) {
    await db.reminders.update(id, {status: 'completed'});
    logActivity('Marked reminder as completed');
    loadReminders();
    showToast('Reminder marked as completed', 'success');
    triggerAutoSync();
}

// --------- PROMISE CALENDAR FUNCTIONS ---------

let currentCalendarDate = new Date();

function loadCalendarData() {
    renderCalendar();
}

async function renderCalendar() {
    const calendarWidget = document.getElementById('calendar-widget');
    const monthYearLabel = document.getElementById('calendar-month-year');
    
    if(!calendarWidget) return;
    
    calendarWidget.innerHTML = '';
    
    const year = currentCalendarDate.getFullYear();
    const month = currentCalendarDate.getMonth();
    
    const firstDayOfMonth = new Date(year, month, 1).getDay();
    const daysInMonth = new Date(year, month + 1, 0).getDate();
    const prevMonthDays = new Date(year, month, 0).getDate();
    
    monthYearLabel.textContent = new Intl.DateTimeFormat('en-US', { month: 'long', year: 'numeric' }).format(currentCalendarDate);
    
    // Get all reminders to highlight dates with promises
    const allReminders = await db.reminders.toArray();
    const promiseDates = new Set(allReminders.map(r => r.callDate));

    // Previous month's days to fill the first row
    for (let i = firstDayOfMonth - 1; i >= 0; i--) {
        const dayDiv = document.createElement('div');
        dayDiv.className = 'calendar-day other-month';
        dayDiv.textContent = prevMonthDays - i;
        calendarWidget.appendChild(dayDiv);
    }
    
    // Current month's days
    const todayStr = new Date().toISOString().split('T')[0];
    for (let day = 1; day <= daysInMonth; day++) {
        const dateStr = `${year}-${String(month + 1).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
        const dayDiv = document.createElement('div');
        dayDiv.className = 'calendar-day';
        if (dateStr === todayStr) dayDiv.classList.add('today');
        if (promiseDates.has(dateStr)) dayDiv.classList.add('has-promise');
        
        dayDiv.innerHTML = `<span>${day}</span>`;
        dayDiv.onclick = () => selectCalendarDate(dateStr, dayDiv);
        calendarWidget.appendChild(dayDiv);
    }
}

function changeCalendarMonth(delta) {
    currentCalendarDate.setMonth(currentCalendarDate.getMonth() + delta);
    renderCalendar();
}

async function selectCalendarDate(dateStr, element) {
    // UI update for selection
    const allDays = document.querySelectorAll('.calendar-day');
    allDays.forEach(d => d.classList.remove('selected'));
    element.classList.add('selected');
    
    const title = document.getElementById('calendar-selected-date-title');
    title.textContent = `Promises for ${new Date(dateStr).toLocaleDateString('en-US', { month: 'long', day: 'numeric', year: 'numeric' })}`;
    
    const tbody = document.querySelector('#calendar-results-table tbody');
    tbody.innerHTML = '<tr><td colspan="4" style="text-align:center;">Searching...</td></tr>';
    
    // Fetch reminders for this specific date
    const results = await db.reminders.where('callDate').equals(dateStr).toArray();
    
    tbody.innerHTML = '';
    if (results.length === 0) {
        tbody.innerHTML = '<tr><td colspan="4" style="text-align:center; padding: 2rem;">No promises found for this date.</td></tr>';
        return;
    }
    
    for (let res of results) {
        const tr = document.createElement('tr');
        tr.innerHTML = `
            <td style="cursor:pointer; color:var(--primary);" onclick="document.querySelector('[data-target=assistant-accounts]').click(); displayAccountDetails('${res.accountNo}')">
                <strong><u>${res.accountNo}</u></strong>
            </td>
            <td><span class="badge" style="background:#F3F4F6; color:#374151;">${res.addedBy}</span></td>
            <td>${res.notes}</td>
            <td>
                <button class="btn-secondary" style="background:#EEF2FF; color:var(--primary); font-size:0.8rem;" onclick="document.querySelector('[data-target=assistant-accounts]').click(); displayAccountDetails('${res.accountNo}')">
                   <i class="fas fa-eye"></i> View
                </button>
            </td>
        `;
        tbody.appendChild(tr);
    }
}

// --------- MANAGER FUNCTIONS ---------

async function loadManagerSummary() {
    const tAccounts = await db.f249.count();
    const tArrearsAccts = await db.arrears.count();
    const tIssuesAccts = await db.issues.count();
    
    // Create Map of F249 Data for matching
    const allF249 = await db.f249.toArray();
    const f249Map = new Map();
    let totalTarget = 0;
    allF249.forEach(acc => {
        const cleanKey = cleanAcc(acc.accountNo);
        f249Map.set(cleanKey, acc);
        totalTarget += (acc.monthlyPay || 0);
    });

    // Arrears Data
    const arrearsList = await db.arrears.toArray();
    let totalArrearsValueSum = 0;
    const arrearsMap = new Map();
    arrearsList.forEach(a => {
        const cleanKey = cleanAcc(a.accountNo);
        const amt = a.arrearsAmount || 0;
        totalArrearsValueSum += amt;
        arrearsMap.set(cleanKey, amt);
    });

    // Issues Data
    const issuesList = await db.issues.toArray();
    const issuesMap = new Map();
    let totalIssueValueSum = 0;
    issuesList.forEach(i => {
        const cleanKey = cleanAcc(i.accountNo);
        const amt = i.issueAmount || 0;
        totalIssueValueSum += amt;
        issuesMap.set(cleanKey, amt);
    });

    // Detailed Breakdown Math (Partitioning Total Monthly Target)
    let countBoth = 0, valBoth = 0;
    let countArrearsOnly = 0, valArrearsOnly = 0;
    let countIssuesOnly = 0, valIssuesOnly = 0;
    let countNormal = 0, valNormal = 0;

    // We iterate F249 map to partition the Target
    for (let [accNo, data] of f249Map) {
        const hasArrears = arrearsMap.has(accNo);
        const hasIssue = issuesMap.has(accNo);
        const mPay = data.monthlyPay || 0;

        if (hasArrears && hasIssue) {
            countBoth++;
            valBoth += mPay;
        } else if (hasIssue) {
            countIssuesOnly++;
            valIssuesOnly += mPay;
        } else if (hasArrears) {
            countArrearsOnly++;
            valArrearsOnly += mPay;
        } else {
            countNormal++;
            valNormal += mPay;
        }
    }

    // Collections Stats
    const payments = await db.payments.toArray();
    let totalCollected = 0;
    let arrearsCollectedAmt = 0;
    let issueCollectedAmt = 0;

    payments.forEach(p => {
        totalCollected += (p.amount || 0);
        arrearsCollectedAmt += (p.arrearsCollected || 0);
        issueCollectedAmt += (p.issueCollected || 0);
    });

    const progressPerc = totalTarget > 0 ? Math.round((totalCollected / totalTarget) * 100) : 0;
    
    // Count unique accounts with any remark
    const allReminders = await db.reminders.toArray();
    const uniqueAcctsWithRemarks = new Set(allReminders.map(r => r.accountNo));
    const remarkCount = uniqueAcctsWithRemarks.size;
    const callPerc = tAccounts > 0 ? Math.round((remarkCount / tAccounts) * 100) : 0;

    // Update Main Cards
    document.getElementById('mgr-total-accounts').textContent = tAccounts.toLocaleString();
    
    // Update Calling Status Card
    if (document.getElementById('mgr-calling-progress')) {
        document.getElementById('mgr-calling-progress').textContent = `${remarkCount} / ${tAccounts}`;
        document.getElementById('mgr-calling-fill').style.width = `${Math.min(callPerc, 100)}%`;
    }
    
    document.getElementById('mgr-arrears-count-total').textContent = tArrearsAccts.toLocaleString();
    document.getElementById('mgr-arrears-total-amount').textContent = `Amount: Rs. ${Math.round(totalArrearsValueSum).toLocaleString()}`;
    document.getElementById('mgr-arrears-collected-total').textContent = `Collected: Rs. ${Math.round(arrearsCollectedAmt).toLocaleString()}`;
    
    document.getElementById('mgr-issue-count-total').textContent = tIssuesAccts.toLocaleString();
    document.getElementById('mgr-issue-total-amount').textContent = `Out Bal: Rs. ${Math.round(totalIssueValueSum).toLocaleString()}`;
    document.getElementById('mgr-issue-collected-total').textContent = `Collected: Rs. ${Math.round(issueCollectedAmt).toLocaleString()}`;
    
    document.getElementById('mgr-total-collection-target').textContent = `Rs. ${Math.round(totalTarget).toLocaleString()}`;
    document.getElementById('mgr-total-collected-amount').textContent = `Collected: Rs. ${Math.round(totalCollected).toLocaleString()}`;

    // Update Breakdown Visuals
    if (document.getElementById('mgr-count-both')) {
        document.getElementById('mgr-count-both').textContent = countBoth.toLocaleString();
        document.getElementById('mgr-val-both').textContent = `Rs. ${Math.round(valBoth).toLocaleString()}`;
        
        document.getElementById('mgr-count-issues').textContent = countIssuesOnly.toLocaleString();
        document.getElementById('mgr-val-issues').textContent = `Rs. ${Math.round(valIssuesOnly).toLocaleString()}`;
        
        document.getElementById('mgr-count-arrears').textContent = countArrearsOnly.toLocaleString();
        document.getElementById('mgr-val-arrears').textContent = `Rs. ${Math.round(valArrearsOnly).toLocaleString()}`;

        if (document.getElementById('mgr-count-normal')) {
            document.getElementById('mgr-count-normal').textContent = countNormal.toLocaleString();
            document.getElementById('mgr-val-normal').textContent = `Rs. ${Math.round(valNormal).toLocaleString()}`;
        }
    }

    // Update Progress UI
    if (document.getElementById('mgr-target-percent')) {
        document.getElementById('mgr-target-percent').textContent = `${progressPerc}%`;
        document.getElementById('mgr-progress-fill').style.width = `${Math.min(progressPerc, 100)}%`;
        document.getElementById('mgr-target-desc').textContent = `Target: Rs. ${Math.round(totalTarget).toLocaleString()} | Collected: Rs. ${Math.round(totalCollected).toLocaleString()}`;
    }

    // Activity Pulse
    const recentLogs = await db.activityLog.reverse().limit(5).toArray();
    const pulseFeed = document.getElementById('mgr-recent-activity');
    if (pulseFeed) {
        pulseFeed.innerHTML = '';
        recentLogs.forEach(log => {
            const time = new Date(log.timestamp).toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
            const li = document.createElement('li');
            li.style.padding = "10px 0"; li.style.borderBottom = "1px solid #f3f4f6"; li.style.fontSize = "0.9rem";
            li.innerHTML = `
                <div style="display:flex; justify-content:space-between;">
                    <strong style="text-transform:capitalize; color:var(--primary);">${log.user}</strong>
                    <span class="text-muted" style="font-size:0.75rem;">${time}</span>
                </div>
                <div>${log.action}</div>
            `;
            pulseFeed.appendChild(li);
        });
    }
}

function filterByStatus(status) {
    const filterSelect = document.getElementById('account-filter-select');
    if (filterSelect) {
        filterSelect.value = status;
        document.querySelector('[data-target="assistant-accounts"]').click();
        loadAccountsList();
    }
}

async function loadActivityLog() {
    const tbody = document.querySelector('#activity-table tbody');
    tbody.innerHTML = '';
    const logs = await db.activityLog.orderBy('id').reverse().limit(500).toArray(); 
    
    logs.forEach(log => {
        const d = new Date(log.timestamp).toLocaleString();
        const tr = document.createElement('tr');
        tr.innerHTML = `
            <td style="white-space:nowrap;">${d}</td>
            <td style="text-transform: capitalize; font-weight:600;">${log.user}</td>
            <td>${log.action}</td>
        `;
        tbody.appendChild(tr);
    });
}

async function loadMasterRecords() {
    const tbody = document.querySelector('#master-accounts-table tbody');
    tbody.innerHTML = '';
    
    const searchTerm = document.getElementById('master-search-input').value.toLowerCase().trim();
    const statusFilter = document.getElementById('master-status-filter') ? document.getElementById('master-status-filter').value : 'all';
    
    let accountKeys = new Set();
    
    if (statusFilter === 'all') {
        const f249Keys = await db.f249.orderBy('accountNo').limit(500).keys();
        f249Keys.forEach(k => accountKeys.add(k));
    } else if (statusFilter === 'arrears') {
        const arrKeys = await db.arrears.orderBy('accountNo').keys();
        const isKeys = await db.issues.orderBy('accountNo').keys();
        const isSet = new Set(isKeys);
        arrKeys.forEach(k => { if (!isSet.has(k)) accountKeys.add(k); });
    } else if (statusFilter === 'issues') {
        const isKeys = await db.issues.orderBy('accountNo').keys();
        const arrKeys = await db.arrears.orderBy('accountNo').keys();
        const arrSet = new Set(arrKeys);
        isKeys.forEach(k => { if (!arrSet.has(k)) accountKeys.add(k); });
    } else if (statusFilter === 'both') {
        const arrKeys = await db.arrears.orderBy('accountNo').keys();
        const isKeys = await db.issues.orderBy('accountNo').keys();
        const isSet = new Set(isKeys);
        arrKeys.forEach(k => { if (isSet.has(k)) accountKeys.add(k); });
    } else if (statusFilter === 'normal') {
        const f249Keys = await db.f249.orderBy('accountNo').keys();
        const arrKeys = await db.arrears.orderBy('accountNo').keys();
        const isKeys = await db.issues.orderBy('accountNo').keys();
        const probSet = new Set([...arrKeys, ...isKeys]);
        f249Keys.forEach(k => { if (!probSet.has(k)) accountKeys.add(k); });
    }

    const finalKeys = Array.from(accountKeys);
    let renderCount = 0;
    
    for(let key of finalKeys) {
        if (renderCount >= 500) break;

        const acc = await db.f249.get(key) || { 
            accountNo: key, 
            customerName: '-', 
            productCode: '-', 
            outstandingAmount: 0 
        };

        if (searchTerm) {
            if (!acc.accountNo.toLowerCase().includes(searchTerm) && 
                !acc.customerName.toLowerCase().includes(searchTerm)) {
                continue;
            }
        }
        
        const ar = await db.arrears.get(acc.accountNo);
        const issues = await db.issues.get(acc.accountNo);
        const hasIssue = !!issues;
        const hasArrears = !!ar;
        
        let colorStyle = "";
        let statusBadge = "Normal";

        if (hasIssue && hasArrears) {
            colorStyle = "background-color: #FED7AA;"; // Light Orange (Both)
            statusBadge = "Critical (Both)";
        } else if (hasIssue) {
            colorStyle = "background-color: #FEE2E2;"; // Light Red (Issues Only)
            statusBadge = "Issue";
        } else if (hasArrears) {
            colorStyle = "background-color: #FEF3C7;"; // Light Yellow (Arrears Only)
            statusBadge = "Arrears";
        }

        const tr = document.createElement('tr');
        if (colorStyle) tr.style = colorStyle;
        
        tr.innerHTML = `
            <td style="cursor:pointer; color:var(--primary);" onclick="document.querySelector('[data-target=assistant-accounts]').click(); displayAccountDetails('${acc.accountNo}')"><strong>${acc.accountNo}</strong></td>
            <td>${acc.customerName}</td>
            <td>${acc.productCode || '-'}</td>
            <td>Rs. ${Math.round(acc.outstandingAmount || 0).toLocaleString()}</td>
            <td class="${hasArrears ? 'text-danger' : ''}">${hasArrears ? 'Rs. ' + Math.round(ar.arrearsAmount).toLocaleString() : '-'}</td>
            <td><span class="badge" style="background: white;">${hasIssue ? 'Rs. ' + Math.round(issues.issueAmount).toLocaleString() : 'No'}</span></td>
            <td><span class="badge" style="background:white; border:1px solid #ddd;">${statusBadge}</span></td>
        `;
        tbody.appendChild(tr);
        renderCount++;
    }
}

async function exportMasterRecords() {
    const statusFilter = document.getElementById('master-status-filter') ? document.getElementById('master-status-filter').value : 'all';
    const searchTerm = document.getElementById('master-search-input').value.toLowerCase().trim();
    
    showToast("Preparing Excel file, please wait...", "info");
    
    let accountKeys = new Set();
    
    if (statusFilter === 'all') {
        const f249Keys = await db.f249.orderBy('accountNo').keys();
        f249Keys.forEach(k => accountKeys.add(k));
    } else if (statusFilter === 'arrears') {
        const arrKeys = await db.arrears.orderBy('accountNo').keys();
        const isKeys = await db.issues.orderBy('accountNo').keys();
        const isSet = new Set(isKeys);
        arrKeys.forEach(k => { if (!isSet.has(k)) accountKeys.add(k); });
    } else if (statusFilter === 'issues') {
        const isKeys = await db.issues.orderBy('accountNo').keys();
        const arrKeys = await db.arrears.orderBy('accountNo').keys();
        const arrSet = new Set(arrKeys);
        isKeys.forEach(k => { if (!arrSet.has(k)) accountKeys.add(k); });
    } else if (statusFilter === 'both') {
        const arrKeys = await db.arrears.orderBy('accountNo').keys();
        const isKeys = await db.issues.orderBy('accountNo').keys();
        const isSet = new Set(isKeys);
        arrKeys.forEach(k => { if (isSet.has(k)) accountKeys.add(k); });
    } else if (statusFilter === 'normal') {
        const f249Keys = await db.f249.orderBy('accountNo').keys();
        const arrKeys = await db.arrears.orderBy('accountNo').keys();
        const isKeys = await db.issues.orderBy('accountNo').keys();
        const probSet = new Set([...arrKeys, ...isKeys]);
        f249Keys.forEach(k => { if (!probSet.has(k)) accountKeys.add(k); });
    }

    const exportData = [];
    const finalKeys = Array.from(accountKeys);
    
    for(let key of finalKeys) {
        const acc = await db.f249.get(key) || { accountNo: key, customerName: '-', productCode: '-', outstandingAmount: 0, mobileNo: '-', monthlyPay:0 };
        
        if (searchTerm) {
            if (!acc.accountNo.toLowerCase().includes(searchTerm) && !acc.customerName.toLowerCase().includes(searchTerm)) continue;
        }

        const ar = await db.arrears.get(key);
        const issues = await db.issues.get(key);
        
        let status = "Normal";
        if (ar && issues) status = "Critical (Both)";
        else if (issues) status = "Issue";
        else if (ar) status = "Arrears";

        // Get latest remark
        const latestRemark = await db.reminders.where('accountNo').equals(key).last();

        exportData.push({
            "Account No": acc.accountNo,
            "Customer Name": acc.customerName,
            "Product": acc.productCode,
            "Mobile No": acc.mobileNo,
            "Total Outstanding": Math.round(acc.outstandingAmount || 0),
            "Monthly Pay": Math.round(acc.monthlyPay || 0),
            "Arrears Amount": ar ? Math.round(ar.arrearsAmount) : 0,
            "Issue Amount": issues ? Math.round(issues.issueAmount) : 0,
            "Current Status": status,
            "Latest Remark": latestRemark ? latestRemark.notes : "-",
            "Promised Date": latestRemark ? latestRemark.callDate : "-"
        });
    }

    if (exportData.length === 0) {
        showToast("No records found to export.", "error");
        return;
    }

    const ws = XLSX.utils.json_to_sheet(exportData);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "MasterRecords");
    XLSX.writeFile(wb, `Singer_Master_Records_${new Date().toISOString().split('T')[0]}.xlsx`);
    showToast(`Successfully exported ${exportData.length} records to Excel!`, "success");
}

async function exportFullBackup() {
    showToast("Preparing backup file...", "info");
    try {
        const backup = {
            f249: await db.f249.toArray(),
            issues: await db.issues.toArray(),
            arrears: await db.arrears.toArray(),
            payments: await db.payments.toArray(),
            reminders: await db.reminders.toArray(),
            activityLog: await db.activityLog.toArray(),
            exportDate: new Date().toISOString(),
            version: 1
        };

        const blob = new Blob([JSON.stringify(backup, null, 2)], { type: 'application/json' });
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = `Singer_Arrears_Backup_${new Date().toISOString().split('T')[0]}.json`;
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        URL.revokeObjectURL(url);
        
        logActivity("Exported full system backup");
        showToast("Backup downloaded successfully!", "success");
    } catch (err) {
        console.error("Backup failed", err);
        showToast("Backup failed. Check console.", "error");
    }
}

async function importFullBackup(event) {
    const file = event.target.files[0];
    if (!file) return;

    const isMerge = confirm("Do you want to MERGE this backup with current data? \n\nClick 'OK' to keep current accounts and only add historical remarks/payments. \nClick 'Cancel' to perform a CLEAN RESTORE (deletes everything and replaces with backup).");

    const reader = new FileReader();
    reader.onload = async function(e) {
        try {
            const data = JSON.parse(e.target.result);
            
            if (isMerge) {
                // MERGE MODE: Only add reminders and payments
                if (data.reminders) await db.reminders.bulkPut(data.reminders);
                if (data.payments) await db.payments.bulkPut(data.payments);
                if (data.activityLog) await db.activityLog.bulkPut(data.activityLog);
                showToast("History merged successfully!", "success");
            } else {
                // CLEAN RESTORE MODE: Clear all and replace
                if (!confirm("CLEAN RESTORE will delete all current data. Are you absolutely sure?")) return;
                
                await db.transaction('rw', db.f249, db.issues, db.arrears, db.payments, db.reminders, db.activityLog, async () => {
                    await db.f249.clear();
                    await db.issues.clear();
                    await db.arrears.clear();
                    await db.payments.clear();
                    await db.reminders.clear();
                    await db.activityLog.clear();

                    if (data.f249) await db.f249.bulkPut(data.f249);
                    if (data.issues) await db.issues.bulkPut(data.issues);
                    if (data.arrears) await db.arrears.bulkPut(data.arrears);
                    if (data.payments) await db.payments.bulkPut(data.payments);
                    if (data.reminders) await db.reminders.bulkPut(data.reminders);
                    if (data.activityLog) await db.activityLog.bulkPut(data.activityLog);
                });
                showToast("System restored successfully!", "success");
            }

            logActivity(isMerge ? "Merged backup history" : "Restored system from backup");
            setTimeout(() => location.reload(), 1000);

        } catch (err) {
            console.error("Restore failed", err);
            showToast("Failed to restore backup. Invalid file format.", "error");
        }
    };
    reader.readAsText(file);
    event.target.value = ''; 
}

function toggleAdvancedSync() {
    const el = document.getElementById('advanced-sync-settings');
    el.classList.toggle('hidden');
}

// Global initialization
window.addEventListener('load', () => {
   checkSyncStatus();
   
   // Heartbeat Auto-Sync: Every 10 minutes (600,000ms)
   setInterval(() => {
       triggerAutoSync();
   }, 600000);
});

// --------- SIMPLE CLOUD SYNC (via Apps Script) ---------

function copyScriptCode() {
    const copyText = document.getElementById("apps-script-code");
    if(!copyText) return;
    copyText.select();
    copyText.setSelectionRange(0, 99999);
    navigator.clipboard.writeText(copyText.value);
    showToast("Script code copied!", "success");
}

async function saveSyncConfig() {
    const url = document.getElementById('sync-url').value.trim();
    if (!url) {
        showToast("Please enter the Web App URL", "error");
        return;
    }
    // Verify basics of URL
    if (!url.startsWith('https://script.google.com')) {
        showToast("Invalid URL. Must be a Google Web App URL.", "error");
        return;
    }
    localStorage.setItem('cloud_sync_url', url);
    showToast("Sync URL saved! Automatic backup enabled.", "success");
    checkSyncStatus();
}

function checkSyncStatus() {
    const url = localStorage.getItem('cloud_sync_url');
    const statusEl = document.getElementById('sync-status');
    const syncBtn = document.getElementById('btn-manual-sync');
    if (url) {
        if(document.getElementById('sync-url')) document.getElementById('sync-url').value = url;
        if(statusEl) statusEl.innerHTML = '<span class="text-success" style="font-weight:700;"><i class="fas fa-check-circle"></i> Sync Enabled</span>';
        if(syncBtn) syncBtn.classList.remove('hidden');
    }
}

async function performManualSync() {
    const url = localStorage.getItem('cloud_sync_url');
    if (!url) return;

    showToast("Syncing to Cloud...", "info");
    try {
        const backupData = {
            f249: await db.f249.toArray(),
            issues: await db.issues.toArray(),
            arrears: await db.arrears.toArray(),
            payments: await db.payments.toArray(),
            reminders: await db.reminders.toArray(),
            activityLog: await db.activityLog.toArray(),
            exportDate: new Date().toISOString()
        };

        await fetch(url, {
            method: 'POST',
            mode: 'no-cors', 
            body: JSON.stringify(backupData),
            headers: { 'Content-Type': 'text/plain' }
        });
        
        showToast("Cloud sync completed!", "success");
        logActivity("Automatic Cloud sync successful");
    } catch (err) {
        console.error("Sync error", err);
        showToast("Cloud sync failed. Check URL.", "error");
    }
}

function triggerAutoSync() {
    if (localStorage.getItem('cloud_sync_url')) {
        performManualSync();
    }
}
