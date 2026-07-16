// State Management
let dataA = null; // Profile Data (個資表)
let dataB = null; // Performance Data (業績表)
let processedEmployees = {}; // Keyed by Name
let uniqueGroups = [];
let selectedGroup = "";
let currentLosers = [];
let activeEmployeeName = null;
let analysisCache = {}; // Cache for AI results

// DOM Elements
const thresholdInput = document.getElementById('threshold');
const thresholdVal = document.getElementById('thresholdVal');
const groupSelect = document.getElementById('groupSelect');
const resetFilesBtn = document.getElementById('resetFilesBtn');
const anonymizeNamesCheckbox = document.getElementById('anonymizeNames');

const uploadView = document.getElementById('uploadView');
const fileInput = document.getElementById('fileInput');
const fileCardA = document.getElementById('fileCardA');
const fileCardB = document.getElementById('fileCardB');
const statusA = document.getElementById('statusA');
const statusB = document.getElementById('statusB');

const dashboardView = document.getElementById('dashboardView');
const loserCountBadge = document.getElementById('loserCount');
const employeeCardsContainer = document.getElementById('employeeCards');

const analysisPanel = document.getElementById('analysisPanel');
const placeholderView = document.getElementById('placeholderView');
const analysisView = document.getElementById('analysisView');

const coachEmpName = document.getElementById('coachEmpName');
const coachEmpMeta = document.getElementById('coachEmpMeta');

// Event Listeners for Threshold Slider
thresholdInput.addEventListener('input', (e) => {
    thresholdVal.textContent = `${e.target.value}%`;
    if (uniqueGroups.length > 0) {
        filterAndRender();
    }
});

// Drag & Drop File Upload Listeners
uploadView.addEventListener('click', () => fileInput.click());
fileInput.addEventListener('change', handleFileSelect);

['dragenter', 'dragover'].forEach(eventName => {
    uploadView.addEventListener(eventName, (e) => {
        e.preventDefault();
        uploadView.classList.add('dragover');
    }, false);
});

['dragleave', 'drop'].forEach(eventName => {
    uploadView.addEventListener(eventName, (e) => {
        e.preventDefault();
        uploadView.classList.remove('dragover');
    }, false);
});

uploadView.addEventListener('drop', (e) => {
    const dt = e.dataTransfer;
    const files = dt.files;
    handleFiles(files);
});

// Handle Multiple Files Selected
function handleFileSelect(e) {
    handleFiles(e.target.files);
}

// Read multiple selected files
function handleFiles(files) {
    if (files.length === 0) return;
    
    Array.from(files).forEach(file => {
        const reader = new FileReader();
        reader.onload = function(e) {
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, { type: 'array' });
            const firstSheetName = workbook.SheetNames[0];
            const worksheet = workbook.Sheets[firstSheetName];
            const json = XLSX.utils.sheet_to_json(worksheet);

            classifyAndStoreFile(file.name, json);
        };
        reader.readAsArrayBuffer(file);
    });
}

// Identify which Excel file is uploaded
function classifyAndStoreFile(filename, json) {
    if (json.length === 0) {
        alert(`${filename} 是空的檔案！`);
        return;
    }

    const firstRowKeys = Object.keys(json[0]);
    
    // Check if it's Table A (Profile Data)
    if (firstRowKeys.includes('姓名') && (firstRowKeys.includes('星座') || firstRowKeys.includes('生肖') || firstRowKeys.includes('血型'))) {
        dataA = json;
        fileCardA.classList.add('loaded');
        statusA.innerHTML = `<span style="color: var(--success);">已成功載入 (${json.length} 筆)</span>`;
    } 
    // Check if it's Table B (Performance Data)
    else if (firstRowKeys.includes('姓名') && (firstRowKeys.includes('月份') || firstRowKeys.includes('綜合達成率') || firstRowKeys.includes('OB毛利額'))) {
        dataB = json;
        fileCardB.classList.add('loaded');
        statusB.innerHTML = `<span style="color: var(--success);">已成功載入 (${json.length} 筆)</span>`;
    } else {
        alert(`無法辨識檔案 ${filename} 的格式。請確保包含正確的欄位名稱！`);
        return;
    }

    // Initialize logic if both files are successfully uploaded
    if (dataA && dataB) {
        setTimeout(processData, 800);
    }
}

// Utility Helpers to parse percentages and numbers from Excel strings/floats
function parsePercent(val) {
    if (val === undefined || val === null || val === '') return 0;
    if (typeof val === 'number') {
        // Excel stores 85% as 0.85. Convert to percentage points (85)
        return val <= 1.0 ? val * 100 : val;
    }
    if (typeof val === 'string') {
        let s = val.replace('%', '').trim();
        return parseFloat(s) || 0;
    }
    return 0;
}

// Parse currency/financial values
function parseNumber(val) {
    if (val === undefined || val === null || val === '') return 0;
    if (typeof val === 'number') return val;
    if (typeof val === 'string') {
        let s = val.replace(/,/g, '').trim();
        return parseFloat(s) || 0;
    }
    return 0;
}

// Clean & Aggregate Excel Data
function processData() {
    processedEmployees = {};
    const groupsSet = new Set();

    // Group B Table data by employee name
    dataB.forEach(row => {
        const name = row['姓名'] ? String(row['姓名']).trim() : '';
        const group = row['組別'] ? String(row['組別']).trim() : '';
        if (!name) return;

        if (group) groupsSet.add(group);

        if (!processedEmployees[name]) {
            processedEmployees[name] = {
                name: name,
                group: group,
                monthsData: [],
                profile: null
            };
        }
        
        // Push this month's raw performance
        processedEmployees[name].monthsData.push({
            month: row['月份'] ? String(row['月份']).trim() : '',
            overallAchievement: parsePercent(row['綜合達成率']),
            obAchievement: parsePercent(row['OB毛利額達成率']),
            obWeightedAchievement: parsePercent(row['加權OB毛利額達成率']),
            newCustomerRatio: parsePercent(row['新客開發比例']),
            obRevenue: parseNumber(row['OB毛利額']),
            obRevenueTarget: parseNumber(row['OB淨毛利額目標']),
            beautyRevenue: parseNumber(row['NB美妝毛利額']),
            beautyRevenueTarget: parseNumber(row['NB美妝毛利額目標']),
            clientTarget: parseNumber(row['客戶數目標']),
            clientActual: parseNumber(row['成交客戶數']),
            clientAchievement: parsePercent(row['客戶數達成率']),
            newAndPausedClients: parseNumber(row['新+停客數']),
            newAndPausedAvg: parseNumber(row['各年資新+停客平均數']),
            seniority: row['年資'] ? String(row['年資']).trim() : ''
        });
    });

    // Match with Profile Data (Table A)
    dataA.forEach(row => {
        const name = row['姓名'] ? String(row['姓名']).trim() : '';
        if (!name) return;

        if (processedEmployees[name]) {
            processedEmployees[name].profile = {
                age: row['年齡'] || '不詳',
                zodiac: row['生肖'] || '不詳',
                horoscope: row['星座'] || '不詳',
                bloodType: row['血型'] || '不詳'
            };
        }
    });

    // Postprocess: Calculate averages & trend direction for each employee
    Object.keys(processedEmployees).forEach(name => {
        const emp = processedEmployees[name];
        
        // Sort months in ascending order (dict order YYYY/MM works)
        emp.monthsData.sort((a, b) => a.month.localeCompare(b.month));

        const count = emp.monthsData.length;
        if (count === 0) return;

        // Sum and average key metrics
        let totalOverall = 0;
        let totalNewCustomerRatio = 0;
        let totalObRevenue = 0;
        let totalObTarget = 0;
        let totalClientTarget = 0;
        let totalClientActual = 0;
        
        emp.monthsData.forEach(m => {
            totalOverall += m.overallAchievement;
            totalNewCustomerRatio += m.newCustomerRatio;
            totalObRevenue += m.obRevenue;
            totalObTarget += m.obRevenueTarget;
            totalClientTarget += m.clientTarget;
            totalClientActual += m.clientActual;
        });

        emp.avgOverallAchievement = Math.round(totalOverall / count);
        emp.avgNewCustomerRatio = Math.round(totalNewCustomerRatio / count);
        
        // Weighted cumulative client achievement to avoid scaling distortion from low-target months
        emp.avgClientAchievement = totalClientTarget > 0 ? Math.round((totalClientActual / totalClientTarget) * 100) : 0;
        
        // Sum total revenue vs target
        emp.totalObRevenue = totalObRevenue;
        emp.totalObTarget = totalObTarget;
        emp.obPeriodAchievement = totalObTarget > 0 ? Math.round((totalObRevenue / totalObTarget) * 100) : 0;
        emp.seniority = emp.monthsData[count - 1].seniority; // get latest seniority

        // Calculate recent month trend (using last 3 months if possible)
        let trend = "起伏平穩";
        if (count >= 3) {
            const m1 = emp.monthsData[count - 3].overallAchievement;
            const m2 = emp.monthsData[count - 2].overallAchievement;
            const m3 = emp.monthsData[count - 1].overallAchievement;
            if (m1 > m2 && m2 > m3) {
                trend = "連續下滑 📉";
            } else if (m1 < m2 && m2 < m3) {
                trend = "持續上升 📈";
            } else if (m3 - m1 < -10) {
                trend = "震盪下滑 📉";
            } else if (m3 - m1 > 10) {
                trend = "震盪上升 📈";
            }
        } else if (count === 2) {
            const m1 = emp.monthsData[0].overallAchievement;
            const m2 = emp.monthsData[1].overallAchievement;
            if (m2 - m1 < -5) trend = "下滑趨勢 📉";
            else if (m2 - m1 > 5) trend = "上升趨勢 📈";
        }
        emp.performanceTrend = trend;
    });

    // Populate group selector
    uniqueGroups = Array.from(groupsSet).sort();
    groupSelect.innerHTML = uniqueGroups.map(g => `<option value="${g}">${g}</option>`).join('');
    groupSelect.disabled = false;
    selectedGroup = uniqueGroups[0] || "";

    // Show Dashboard, Hide Upload View
    uploadView.style.display = 'none';
    dashboardView.classList.add('active');
    resetFilesBtn.style.display = 'flex';

    // Add group change handler
    groupSelect.addEventListener('change', (e) => {
        selectedGroup = e.target.value;
        filterAndRender();
        resetRightPanel();
    });

    filterAndRender();
}

// Reset right analysis panel when switching groups
function resetRightPanel() {
    activeEmployeeName = null;
    analysisView.style.display = 'none';
    placeholderView.style.display = 'flex';
}

// Filter employees based on selected group & achievement threshold
function filterAndRender() {
    const threshold = parseInt(thresholdInput.value, 10);
    currentLosers = [];

    Object.keys(processedEmployees).forEach(name => {
        const emp = processedEmployees[name];
        if (emp.group === selectedGroup && emp.avgOverallAchievement < threshold) {
            currentLosers.push(emp);
        }
    });

    // Sort losers by lowest achievement first
    currentLosers.sort((a, b) => a.avgOverallAchievement - b.avgOverallAchievement);

    // Update badge count
    loserCountBadge.textContent = `${currentLosers.length} 人`;

    // Render employee cards
    if (currentLosers.length === 0) {
        employeeCardsContainer.innerHTML = `
            <div style="text-align: center; color: var(--text-secondary); padding: 32px 16px; font-size: 0.9rem;">
                🎉 此組別內無低於 ${threshold}% 門檻的專員。
            </div>
        `;
        return;
    }

    employeeCardsContainer.innerHTML = currentLosers.map(emp => `
        <div class="employee-card ${activeEmployeeName === emp.name ? 'active' : ''}" onclick="selectEmployee('${emp.name.replace(/'/g, "\\'")}')">
            <div class="emp-info">
                <h4>${emp.name}</h4>
                <p>年資: ${emp.seniority} • ${emp.performanceTrend}</p>
            </div>
            <div class="emp-metrics">
                <div class="rate">${emp.avgOverallAchievement}%</div>
                <div class="label">平均綜合達成</div>
            </div>
        </div>
    `).join('');
}

// Handle Employee click
function selectEmployee(name) {
    activeEmployeeName = name;
    
    // Highlight active card
    const cards = document.querySelectorAll('.employee-card');
    cards.forEach(card => {
        const cardName = card.querySelector('h4').textContent;
        if (cardName === name) {
            card.classList.add('active');
        } else {
            card.classList.remove('active');
        }
    });

    placeholderView.style.display = 'none';
    
    // Generate and render local diagnostic metrics + AI Prompt preview
    renderLocalDiagnosticsAndPrompt(name);
}

// Mask name for privacy (e.g. 王淑儀 -> 王*儀 專員)
function getAnonymizedName(realName) {
    if (!realName) return "專員";
    const name = realName.trim();
    if (name.length <= 1) return name;
    if (name.length === 2) return name[0] + "* 專員";
    if (name.length === 3) return name[0] + "*" + name[2] + " 專員";
    // 4 chars or more (e.g. 歐陽菲菲 -> 歐**菲 專員)
    const stars = "*".repeat(name.length - 2);
    return name[0] + stars + name[name.length - 1] + " 專員";
}

// Generate Prompt & Render Preview UI
function renderLocalDiagnosticsAndPrompt(name) {
    const emp = processedEmployees[name];
    const profile = emp.profile || { age: '不詳', zodiac: '不詳', horoscope: '不詳', bloodType: '不詳' };

    // Check if name anonymization checkbox is checked
    const isAnonymize = anonymizeNamesCheckbox && anonymizeNamesCheckbox.checked;
    const promptEmpName = isAnonymize ? getAnonymizedName(name) : name;

    coachEmpName.textContent = name; // Always show real name locally on UI
    coachEmpMeta.textContent = `${emp.group} • 年資: ${emp.seniority} • 年齡: ${profile.age}歲 • 星座/血型/生肖: ${profile.horoscope}座/${profile.bloodType}型/屬${profile.zodiac}`;

    // 1. Calculate and Render Local Metrics Summary (0 Token JS logic)
    const metricsList = [];
    metricsList.push(`<li>🎯 <strong>平均綜合達成率 (簡單平均)：</strong><span style="color: ${emp.avgOverallAchievement < 120 ? 'var(--error)' : 'var(--success)'}; font-weight:700;">${emp.avgOverallAchievement}%</span></li>`);
    metricsList.push(`<li>📉 <strong>近期綜合達成率走勢 (趨勢)：</strong>${emp.performanceTrend}</li>`);
    metricsList.push(`<li>👤 <strong>累積客戶數達成率 (加權值)：</strong><span style="color: ${emp.avgClientAchievement < 90 ? 'var(--error)' : 'var(--success)'}; font-weight:700;">${emp.avgClientAchievement}%</span></li>`);
    metricsList.push(`<li>🆕 <strong>平均新客開發比率 (簡單平均)：</strong>${emp.avgNewCustomerRatio}%</li>`);
    
    // Analyze core pain points locally
    const painPoints = [];
    if (emp.avgOverallAchievement < 120) painPoints.push("平均綜合達成率低於 120% 門檻");
    if (emp.avgNewCustomerRatio < 20) painPoints.push("平均新客開發比率偏低（低於 20%，有吃老本隱憂）");
    if (emp.avgClientAchievement < 90) painPoints.push("累積客戶數達成率未達標（低於 90%）");
    if (emp.performanceTrend.includes("📉")) painPoints.push("近月業績呈下滑走勢");
    
    if (painPoints.length > 0) {
        metricsList.push(`<li style="margin-top:8px; border-top: 1px dashed var(--border-color); padding-top: 8px; color: var(--warning);">⚠️ <strong>主要數據痛點：</strong><br>${painPoints.map(p => `• ${p}`).join('<br>')}</li>`);
    } else {
        metricsList.push(`<li style="margin-top:8px; border-top: 1px dashed var(--border-color); padding-top: 8px; color: var(--success);">✅ <strong>目前表現：</strong>表現良好，無顯著數據痛點。</li>`);
    }
    
    document.getElementById('localMetricsSummary').innerHTML = metricsList.join('');

    // 2. Render Local Profile Info
    const profileList = [];
    profileList.push(`<li>🌌 <strong>星座：</strong>${profile.horoscope}座 (待 AI 分析溝通偏好)</li>`);
    profileList.push(`<li>🩸 <strong>血型：</strong>${profile.bloodType}型 (待 AI 分析抗壓防衛特質)</li>`);
    profileList.push(`<li>🐎 <strong>生肖：</strong>屬${profile.zodiac} (待 AI 分析性格盲點)</li>`);
    profileList.push(`<li>📅 <strong>年齡與年資：</strong>${profile.age}歲 / ${emp.seniority}</li>`);
    
    document.getElementById('localProfileSummary').innerHTML = profileList.join('');

    // 3. Synthesize the System Prompt for Gemini Web Page
    const recentMonthsText = emp.monthsData.slice(-3).map(m => 
        `- ${m.month}月: 綜合達成率 ${m.overallAchievement}%, OB達成率 ${m.obAchievement}%, 新客開發比 ${m.newCustomerRatio}%, OB毛利額 ${m.obRevenue}元(目標:${m.obRevenueTarget}元), NB美妝毛利額 ${m.beautyRevenue}元(目標:${m.beautyRevenueTarget}元), 成交客戶數 ${m.clientActual}戶(目標:${m.clientTarget}戶)`
    ).join('\n');

    const promptText = `你現在是一位頂尖的企業銷售業績輔導教練。請根據以下專員的【業績數據】與【個資性格特質】，為他量身定制一套客製化輔導策略、一對一溝通模擬腳本與下週具體行動方案。

【專員基本資訊】
- 姓名: ${promptEmpName}
- 年資: ${emp.seniority}
- 年齡: ${profile.age}歲
- 星座: ${profile.horoscope}座
- 生肖: 屬${profile.zodiac}
- 血型: ${profile.bloodType}型
- 歷史平均綜合達成率 (各月簡單平均): ${emp.avgOverallAchievement}%
- 累積客戶數達成率 (歷史加權累積值): ${emp.avgClientAchievement}%
- 歷史平均新客開發比例 (各月簡單平均): ${emp.avgNewCustomerRatio}%
- 近期綜合達成率走勢: ${emp.performanceTrend}

【近三個月業績細節】
${recentMonthsText}

【數據核心痛點】
${painPoints.length > 0 ? painPoints.map(p => `• ${p}`).join('\n') : "• 無顯著數據痛點，但需進行日常輔導"}

請以 **繁體中文 (zh-TW)** 生成以下三部分，要求內容精準具體，切忌空泛空話：

1. 💡 輔導策略 (Strategy)
   - 分析該專員的性格特質（結合${profile.horoscope}座、${profile.bloodType}型、屬${profile.zodiac}的性格偏好與盲點）。
   - 說明主管如何與他約談，並特別說明「如何避免激起其好勝心或防衛防護心理」。

2. 💬 一對一模擬對話劇本 (Script)
   請用主管與專員一對一談話的對白形式呈現：
   - 步驟一：同理心開場（消除防備心，肯定其努力或近期細節）
   - 步驟二：以數據引導發現問題（利用上述業績痛點，不以指責語氣，而是問句引導專員主動認清缺口）
   - 步驟三：共同制定安全感目標與行動協議（設定下週改進小目標）

3. 📅 下週具體行動方案 (Action Plan)
   - 列出 3 個具體、可量化、小步快跑的下週改進任務。
`;

    // Preview Prompt inside Textbox
    const previewTextarea = document.getElementById('promptPreviewText');
    previewTextarea.value = promptText;

    // Show analysis view
    analysisView.style.display = 'flex';
    document.getElementById('copySuccessAlert').style.display = 'none'; // reset copy alert
    lucide.createIcons();

    // 4. Bind Copy Action
    const copyBtn = document.getElementById('copyPromptBtn');
    copyBtn.onclick = function() {
        previewTextarea.select();
        previewTextarea.setSelectionRange(0, 99999); // for mobile devices
        
        navigator.clipboard.writeText(promptText).then(() => {
            const successAlert = document.getElementById('copySuccessAlert');
            successAlert.style.display = 'flex';
            lucide.createIcons();
            
            // Auto hide after 4 seconds
            setTimeout(() => {
                successAlert.style.display = 'none';
            }, 4000);
        }).catch(err => {
            console.error('無法複製文字: ', err);
            alert('複製失敗，請手動全選下方預覽框複製。');
        });
    };
}

// Reset application and allow uploading new files
resetFilesBtn.addEventListener('click', () => {
    dataA = null;
    dataB = null;
    processedEmployees = {};
    uniqueGroups = [];
    selectedGroup = "";
    currentLosers = [];
    activeEmployeeName = null;
    analysisCache = {};

    // Restore cards
    fileCardA.classList.remove('loaded');
    fileCardB.classList.remove('loaded');
    statusA.textContent = "未上傳";
    statusB.textContent = "未上傳";

    groupSelect.innerHTML = '<option value="">請先上傳檔案...</option>';
    groupSelect.disabled = true;

    // Reset views
    dashboardView.classList.remove('active');
    resetFilesBtn.style.display = 'none';
    uploadView.style.display = 'flex';
    
    resetRightPanel();
});

// Initialize Icons on first load
lucide.createIcons();

// Modal for Metrics Description Logic
function showMetricsModal() {
    metricsModal.style.display = 'flex';
    setTimeout(() => {
        metricsModal.classList.add('active');
    }, 10);
}

function hideMetricsModal() {
    metricsModal.classList.remove('active');
    setTimeout(() => {
        metricsModal.style.display = 'none';
    }, 300);
}

// Bind Privacy Checkbox change event to refresh prompt instantly if active
if (anonymizeNamesCheckbox) {
    anonymizeNamesCheckbox.addEventListener('change', () => {
        if (activeEmployeeName) {
            renderLocalDiagnosticsAndPrompt(activeEmployeeName);
        }
    });
}

// Bind Modal Events globally (safe for dynamic elements)
document.addEventListener('click', (e) => {
    // Check if clicked the open button or child icon
    if (e.target.closest('#openMetricsInfoBtn')) {
        showMetricsModal();
    }
    // Check if clicked the close button
    if (e.target.closest('#closeMetricsModalBtn')) {
        hideMetricsModal();
    }
    // Check if clicked outside modal body
    if (e.target === metricsModal) {
        hideMetricsModal();
    }
});

// Auto-testing helper: If URL has ?test=true, fetch Excel files directly from server and load them
const urlParams = new URLSearchParams(window.location.search);
if (urlParams.get('test') === 'true') {
    console.log('Automated testing mode active. Fetching Excel files...');
    
    // Helper to fetch and convert a file
    async function loadTestFile(filename, isTableA) {
        try {
            const response = await fetch(filename);
            if (!response.ok) throw new Error(`HTTP error! status: ${response.status}`);
            const arrayBuffer = await response.arrayBuffer();
            const workbook = XLSX.read(new Uint8Array(arrayBuffer), { type: 'array' });
            const firstSheetName = workbook.SheetNames[0];
            const worksheet = workbook.Sheets[firstSheetName];
            const json = XLSX.utils.sheet_to_json(worksheet);
            
            classifyAndStoreFile(filename, json);
            console.log(`Successfully fetched and loaded ${filename}`);
        } catch (e) {
            console.error(`Failed to auto-load ${filename}:`, e);
        }
    }

    // Load both files sequentially
    (async function() {
        await loadTestFile('表格A基本資料.xlsx', true);
        await loadTestFile('表格B業績(輕量化範例).xlsx', false);
    })();
}
