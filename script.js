document.addEventListener('DOMContentLoaded', () => {
    // DOM Elements
    const btnSettings = document.getElementById('btn-settings');
    const btnCloseModal = document.getElementById('btn-close-modal');
    const btnSaveSettings = document.getElementById('btn-save-settings');
    const modal = document.getElementById('settings-modal');
    const inputApiKey = document.getElementById('input-api-key');
    const inputProject = document.getElementById('input-project');
    
    const btnGenerate = document.getElementById('btn-generate');
    const btnExport = document.getElementById('btn-export');
    const statusMessage = document.getElementById('status-message');
    const resultContent = document.getElementById('result-content');
    
    const inputPrompt = document.getElementById('input-prompt');
    const inputUsCount = document.getElementById('input-us-count');
    const inputAcCount = document.getElementById('input-ac-count');

    // State
    let currentResult = null; // Store the latest AI result for export

    // Load Settings
    const loadSettings = () => {
        const apiKey = localStorage.getItem('geminiApiKey') || '';
        const project = localStorage.getItem('projectName') || '';
        inputApiKey.value = apiKey;
        if(inputProject) inputProject.value = project;
    };

    // Save Settings
    const saveSettings = () => {
        localStorage.setItem('geminiApiKey', inputApiKey.value.trim());
        closeModal();
        showStatus('Settings saved successfully.', 'success');
    };

    // Auto-save project name
    inputProject.addEventListener('input', () => {
        localStorage.setItem('projectName', inputProject.value.trim());
    });

    // Modal Handlers
    const openModal = () => modal.classList.remove('hidden');
    const closeModal = () => modal.classList.add('hidden');

    btnSettings.addEventListener('click', openModal);
    btnCloseModal.addEventListener('click', closeModal);
    btnSaveSettings.addEventListener('click', saveSettings);
    
    modal.addEventListener('click', (e) => {
        if (e.target === modal) closeModal();
    });

    // Utility
    const showStatus = (msg, type = 'error') => {
        statusMessage.textContent = msg;
        statusMessage.className = `status-message ${type}`;
        setTimeout(() => {
            statusMessage.classList.add('hidden');
        }, 5000);
    };

    const setGeneratingState = (isGenerating) => {
        if (isGenerating) {
            btnGenerate.disabled = true;
            btnGenerate.innerHTML = '<svg class="spinner" width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><line x1="12" y1="2" x2="12" y2="6"></line><line x1="12" y1="18" x2="12" y2="22"></line><line x1="4.93" y1="4.93" x2="7.76" y2="7.76"></line><line x1="16.24" y1="16.24" x2="19.07" y2="19.07"></line><line x1="2" y1="12" x2="6" y2="12"></line><line x1="18" y1="12" x2="22" y2="12"></line><line x1="4.93" y1="19.07" x2="7.76" y2="16.24"></line><line x1="16.24" y1="7.76" x2="19.07" y2="4.93"></line></svg> Generating...';
        } else {
            btnGenerate.disabled = false;
            btnGenerate.innerHTML = '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polygon points="13 2 3 14 12 14 11 22 21 10 12 10 13 2"></polygon></svg> Generate User Story';
        }
    };

    // Format Acceptance Criteria for UI & Excel
    const formatAcForExcel = (acList) => {
        return acList.map((ac, idx) => {
            let lines = [`Scenario ${idx + 1} - ${ac.scenario}`];
            if (ac.given) ac.given.forEach(g => lines.push(`- Given ${g}`));
            if (ac.when) ac.when.forEach(w => lines.push(`- When ${w}`));
            if (ac.then) ac.then.forEach(t => lines.push(`- Then ${t}`));
            if (ac.and) ac.and.forEach(a => lines.push(`- And ${a}`));
            if (ac.but) ac.but.forEach(b => lines.push(`- But ${b}`));
            return lines.join('\n');
        }).join('\n\n');
    };

    // Render Result to UI
    const renderResult = (stories) => {
        if (!Array.isArray(stories)) {
            stories = [stories];
        }
        
        resultContent.classList.remove('empty');
        
        const tableRows = stories.map((data, index) => {
            const acText = formatAcForExcel(data.acceptance_criteria);
            return `
                <tr>
                    <td>${index + 1}</td>
                    <td contenteditable="true">${data.id || 'N/A'}</td>
                    <td contenteditable="true">${data.epic || 'N/A'}</td>
                    <td contenteditable="true">${data.role}</td>
                    <td contenteditable="true">${data.action}</td>
                    <td contenteditable="true">${data.benefit}</td>
                    <td class="ac-cell" contenteditable="true">${acText.replace(/\n/g, '<br>')}</td>
                    <td contenteditable="true"></td>
                    <td contenteditable="true"></td>
                </tr>
            `;
        }).join('');
        
        resultContent.innerHTML = `
            <div class="table-responsive">
                <table class="excel-table">
                    <thead>
                        <tr>
                            <th>No.</th>
                            <th>ID</th>
                            <th>Epic</th>
                            <th>As a (role/activity)</th>
                            <th>I want (action/activity)</th>
                            <th>So that (benefit/reason)</th>
                            <th>Acceptance Criteria</th>
                            <th>Note</th>
                            <th>Total</th>
                        </tr>
                    </thead>
                    <tbody>
                        ${tableRows}
                    </tbody>
                </table>
            </div>
        `;
        btnExport.disabled = false;
    };

    // Export to Excel
    btnExport.addEventListener('click', () => {
        if (!currentResult) return;

        const projectName = inputProject.value.trim() || 'Unknown Project';

        // Create workbook and worksheet
        const wb = XLSX.utils.book_new();
        
        // Custom headers to match user request
        const wsData = [
            ["USER STORIES AND ACCEPTANCE CRETERIA MANAGEMENT"],
            [`Project: ${projectName}`],
            ["Version: 1.0"],
            [`Date: ${new Date().toLocaleDateString()}`],
            [], // empty row
            ["No.", "ID", "Epic", "As a (role/activity)", "I want (action/activity)", "So that (benefit/reason)", "Acceptance Creteria", "Note", "Total"]
        ];

        // Read directly from the DOM to capture any user edits
        const rows = document.querySelectorAll('.excel-table tbody tr');
        rows.forEach((row, index) => {
            const cells = row.querySelectorAll('td');
            if (cells.length === 9) {
                wsData.push([
                    index + 1, // No.
                    cells[1].innerText.trim(), // ID
                    cells[2].innerText.trim(), // Epic
                    cells[3].innerText.trim(), // As a
                    cells[4].innerText.trim(), // I want
                    cells[5].innerText.trim(), // So that
                    cells[6].innerText.trim(), // Acceptance Criteria
                    cells[7].innerText.trim(), // Note
                    cells[8].innerText.trim()  // Total
                ]);
            }
        });

        const ws = XLSX.utils.aoa_to_sheet(wsData);
        
        // Merge cells for headers
        if(!ws['!merges']) ws['!merges'] = [];
        ws['!merges'].push({ s: { r: 0, c: 0 }, e: { r: 0, c: 8 } }); // Title
        
        // Set column widths
        ws['!cols'] = [
            { wch: 5 },   // No.
            { wch: 10 },  // ID
            { wch: 25 },  // Epic
            { wch: 20 },  // As a
            { wch: 40 },  // I want
            { wch: 40 },  // So that
            { wch: 80 },  // Acceptance Criteria
            { wch: 15 },  // Note
            { wch: 10 }   // Total
        ];

        XLSX.utils.book_append_sheet(wb, ws, "User Stories");
        XLSX.writeFile(wb, `${projectName.replace(/\\s+/g, '_')}_UserStories.xlsx`);
    });

    // Call Gemini API
    btnGenerate.addEventListener('click', async () => {
        const apiKey = localStorage.getItem('geminiApiKey');
        if (!apiKey) {
            showStatus('Please set your Gemini API Key in Settings first.');
            openModal();
            return;
        }

        const userPromptStr = inputPrompt.value.trim();
        if (!userPromptStr) {
            showStatus('Please enter your project context or requirements.');
            return;
        }

        const usCount = inputUsCount.value || 5;
        const acCount = inputAcCount.value || 3;

        statusMessage.classList.add('hidden');
        setGeneratingState(true);

        const prompt = `
            You are an expert Agile Business Analyst. The user will provide a short prompt describing a project, app, or feature.
            Your task:
            1. Analyze the user's request. Brainstorm the core features and break them down into multiple logical, small User Stories.
            2. Generate EXACTLY ${usCount} User Stories based on the prompt.
            3. Each User Story MUST include EXACTLY ${acCount} Acceptance Criteria scenarios in BDD format (Scenario, Given, When, Then, And, But).
            4. CRITICAL RULE: Ensure that the User Stories and their Acceptance Criteria do NOT overlap in ideas or logic. They must be distinct, mutually exclusive, and cover different non-overlapping aspects of the requirement.
            5. Each User Story MUST follow the INVEST principle.
            6. Language: MUST match the language of the User Prompt.

            User Prompt: "${userPromptStr}"

            Respond STRICTLY with a valid JSON ARRAY containing multiple User Story objects matching this exact structure. Do not wrap in markdown or add any other text.
            [
              {
                "epic": "Epic Name (e.g. QUẢN LÝ TÀI KHOẢN)",
                "id": "US-001",
                "role": "The user role (As a/Là một...)",
                "action": "The action (I want to/tôi muốn...)",
                "benefit": "The benefit (So that/để...)",
                "invest_analysis": {
                  "independent": true,
                  "negotiable": true,
                  "valuable": true,
                  "estimable": true,
                  "small": true,
                  "testable": true
                },
                "acceptance_criteria": [
                  {
                    "scenario": "Scenario title",
                    "given": ["Condition 1", "Condition 2"],
                    "when": ["Action"],
                    "then": ["Result 1", "Result 2"],
                    "and": ["Optional and", "Can be empty array"],
                    "but": ["Optional but", "Can be empty array"]
                  }
                ]
              }
            ]
        `;

        try {
            const response = await fetch(`https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key=${apiKey}`, {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({
                    contents: [{ parts: [{ text: prompt }] }],
                    generationConfig: {
                        temperature: 0.2,
                        responseMimeType: "application/json"
                    }
                })
            });

            if (!response.ok) {
                const errData = await response.json();
                throw new Error(errData.error?.message || 'API request failed');
            }

            const data = await response.json();
            const textResponse = data.candidates[0].content.parts[0].text;
            
            let cleanJson = textResponse.trim();
            if (cleanJson.startsWith('```json')) {
                cleanJson = cleanJson.substring(7, cleanJson.length - 3).trim();
            } else if (cleanJson.startsWith('```')) {
                cleanJson = cleanJson.substring(3, cleanJson.length - 3).trim();
            }
            
            // Xử lý an toàn nếu AI lỡ sinh ra mảng JSON rỗng hoặc sai cú pháp
            try {
                currentResult = JSON.parse(cleanJson);
                renderResult(currentResult);
            } catch (e) {
                console.error('Lỗi parse JSON:', cleanJson);
                throw new Error('AI trả về dữ liệu không đúng chuẩn JSON. Hãy thử lại!');
            }
            
        } catch (error) {
            console.error('Error generating:', error);
            showStatus('Error generating: ' + error.message);
        } finally {
            setGeneratingState(false);
        }
    });

    // Init
    loadSettings();
});
