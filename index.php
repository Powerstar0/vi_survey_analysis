<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>VI Survey Analysis | AI-Powered Polling Analysis Tool</title>
    <script src="https://cdn.tailwindcss.com"></script>
    <!-- Libraries for data parsing and analysis -->
    <script src="https://cdnjs.cloudflare.com/ajax/libs/PapaParse/5.4.1/papaparse.min.js" integrity="sha512-dfX5uYVXzyU8+KHqj8bjo7UkOdg18PaOtpa48djpNbZHwExddghZ+ZmzWT06R5v6NSk3ZUfsH6FNEDepLx9hPQ==" crossorigin="anonymous" referrerpolicy="no-referrer"></script>
    <script src="https://cdn.jsdelivr.net/npm/chart.js"></script>
    <script src="https://unpkg.com/simple-statistics@7.7.5/dist/simple-statistics.min.js"></script>
    <script src="https://cdn.jsdelivr.net/npm/jstat@latest/dist/jstat.min.js"></script>
    <!-- Libraries for reading .docx and .pdf files -->
    <script src="https://cdnjs.cloudflare.com/ajax/libs/mammoth/1.5.1/mammoth.browser.min.js"></script>
    <script src="https://cdnjs.cloudflare.com/ajax/libs/pdf.js/2.11.338/pdf.min.js"></script>
    <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap" rel="stylesheet">
    <style>
        body { font-family: 'Inter', sans-serif; }
        .spinner {
            border: 4px solid rgba(0, 0, 0, 0.1);
            width: 36px;
            height: 36px;
            border-radius: 50%;
            border-left-color: #3b82f6;
            animation: spin 1s ease infinite;
        }
        #load-status {
            min-height: 1.5em;
            font-size: 0.875rem;
            color: #374151;
            background-color: #f9fafb;
            border: 1px solid #d1d5db;
            border-radius: 0.5rem;
            padding: 0.5em 1em;
            margin-top: 0.5em;
            text-align: center;
        }
        #load-status:empty { display: none; }
        @keyframes spin {
            0% { transform: rotate(0deg); }
            100% { transform: rotate(360deg); }
        }
        .tab-button { transition: all 0.3s ease; }
        .tab-button.active {
            border-color: #3b82f6;
            background-color: #eff6ff;
            color: #3b82f6;
            font-weight: 600;
        }
        .analysis-card { display: none; }
        .analysis-card.active { display: block; }
        [x-cloak] { display: none !important; }
        /* Make the styles look more modern */
        .prose img { max-width: 100%; height: auto; }
        .prose table { width: 100%; border-collapse: collapse; margin-top: 1em; }
        .prose table td, .prose table th { padding: 0.25em 0.5em; border: 1px solid #ddd; }
        .prose table th { background-color: #f9fafb; text-align: left; }
        .prose table tr:nth-child(even) { background-color: #f3f4f6; }
        .prose table tr:hover { background-color: #e5e7eb; }
        .prose blockquote { border-left: 4px solid #3b82f6; padding-left: 1em; color: #6b7280; font-style: italic; margin: 1em 0; }
        .prose code { background-color: #f3f4f6; padding: 0.2em 0.4em; border-radius: 0.25rem; font-family: 'Fira Code', monospace; }
        .prose pre { background-color: #1f2937; color: #f9fafb; padding: 1em; border-radius: 0.5rem; overflow-x: auto; }
        .prose pre code { background-color: transparent; color: inherit; padding: 0; border-radius: 0; }
        .prose a { color: #3b82f6; text-decoration: none; }
        .prose a:hover { text-decoration: underline; }
        .prose h1, .prose h2, .prose h3, .prose h4, .prose h5, .prose h6 { margin-top: 1em; margin-bottom: 0.5em; }
        .prose p { margin-top: 0.5em; margin-bottom: 0.5em; line-height: 1.6; }
        .step-indicator {
            display: inline-block;
            background-color: #3b82f6;
            color: white;
            border-radius: 9999px;
            width: 1.5em;
            height: 1.5em;
            text-align: center;
            line-height: 1.5em;
            font-weight: bold;
            margin-right: 0.5em;
        }
        .file-input {
            border: 2px dashed #d1d5db;
            padding: 1em;
            border-radius: 0.5rem;
            cursor: pointer;
            transition: border-color 0.3s ease;
        }
        .file-input.dragover,
        .file-input:hover {
            border-color: #3b82f6; /* A blue color */
            background-color: #f0f9ff; /* A light blue background */
        }
        .file-input input[type="file"] {
            display: block;
            width: 100%;
            height: 100%;
            /* opacity: 0; */
            cursor: pointer;
        }
        .file-input label {
            display: block;
            margin-top: 0.5em;
        }
        .error-message {
            color: red;
            background-color: #fee2e2;
            border: 1px solid #f87171;
            padding: 1em;
            border-radius: 1rem;
            margin-top: 0.5em;
            white-space: pre-wrap;
            font-family: 'Courier New', Courier, monospace;
            font-size: 0.875rem;
            line-height: 1.4;
            text-align: left;
        }
    </style>
    <script src="https://cdn.jsdelivr.net/npm/alpinejs@3.x.x/dist/cdn.min.js" defer></script>
</head>
<body class="bg-gray-50 text-gray-800">

    <div class="container mx-auto p-4 md:p-8" x-data="pollingApp()" x-init="init()">
        <header class="text-center mb-8">
            <h1 class="text-4xl font-bold text-gray-900">VI Survey Analysis</h1>
            <h1 class="text-2xl text-gray-900">AI-Powered Polling Analysis Tool</h1>
        </header>

        <!-- Main Grid Layout -->
        <div class="grid grid-cols-1 lg:grid-cols-12 gap-8">

            <!-- Control Panel -->
            <aside class="lg:col-span-4 bg-white p-6 rounded-2xl shadow-lg border border-gray-200">
                
                <!-- Dataset Management -->
                <div class="mb-6">
                    <h2 class="text-2xl font-bold mb-4 border-b pb-3"><span class="step-indicator">1.</span> Load Data</h2>
                    
                    <div class="space-y-4 bg-gray-50 p-4 rounded-lg" id="data-upload-section">
                        <p class="text-md text-gray-600 mt-2">Upload your survey and data to generate instant analysis.</p>
                        <input type="text" id="new-dataset-name" x-model="newDatasetName" placeholder="Dataset Name (e.g., Wave 1)" class="w-full p-2 border border-gray-300 rounded-md">

                        <div class="file-input" id="survey-file-drop-area">
                            <label for="survey-file-upload" class="text-sm font-medium">Survey File (.txt, .docx, .pdf)</label>
                            <input type="file" @change="surveyFile = $event.target.files[0]" id="survey-file-upload" class="w-full text-sm text-gray-500 file:mr-4 file:py-2 file:px-4 file:rounded-full file:border-0 file:text-sm file:font-semibold file:bg-blue-50 file:text-blue-700 hover:file:bg-blue-100" accept=".txt,.docx,.pdf">
                        </div>

                        <div class="file-input" id="data-file-drop-area">
                            <label for="data-file-upload" class="text-sm font-medium">Data File (.csv)</label>
                            <input type="file" @change="dataFile = $event.target.files[0]" id="data-file-upload" class="w-full text-sm text-gray-500 file:mr-4 file:py-2 file:px-4 file:rounded-full file:border-0 file:text-sm file:font-semibold file:bg-blue-50 file:text-blue-700 hover:file:bg-blue-100" accept=".csv">
                        </div>

                        <button @click="handleLoadData" :disabled="!newDatasetName || !surveyFile || !dataFile" class="w-full bg-blue-600 text-white font-bold py-2 px-4 rounded-lg hover:bg-blue-700 transition-colors disabled:bg-gray-400 disabled:cursor-not-allowed">
                            Load Dataset
                        </button>
                    </div>
                    <div x-show="isLoading" class="flex justify-center mt-4"><div class="spinner"></div></div>
                    <div id="load-status" x-text="loadStatus" class="mt-3 text-center text-sm"></div>
                    <div class="space-y-4 bg-gray-50 p-4 rounded-lg hidden" id="data-upload-reset">
                        <button @click="newDatasetName = ''; surveyFile = null; dataFile = null" class="w-full bg-red-600 text-white font-bold py-2 px-4 rounded-lg hover:bg-red-700 transition-colors">
                            Upload New Dataset
                        </button>
                    </div>
                </div>

                <!-- Analysis Controls -->
                <div id="analysis-controls" x-show="datasetLoaded" x-cloak>
                    <h2 class="text-2xl font-bold mb-4 border-b pb-3"><span class="step-indicator">2.</span> Choose Analysis</h2>

                    <div class="border-b border-gray-200 mb-4">
                        <nav class="-mb-px flex space-x-2 overflow-x-auto" aria-label="Tabs">
                            <button class="tab-button active whitespace-nowrap py-3 px-1 border-b-2 font-medium text-sm" data-tab="toplines">Toplines</button>
                            <button class="tab-button whitespace-nowrap py-3 px-1 border-b-2 font-medium text-sm" data-tab="crosstabs">Crosstabs</button>
                            <button class="tab-button whitespace-nowrap py-3 px-1 border-b-2 font-medium text-sm" data-tab="advanced">Advanced</button>
                            <button class="tab-button whitespace-nowrap py-3 px-1 border-b-2 font-medium text-sm" data-tab="bootstrap">Bootstrap</button>
                            <button class="tab-button whitespace-nowrap py-3 px-1 border-b-2 font-medium text-sm" data-tab="summary">Executive Summary</button>
                        </nav>
                    </div>

                    <!-- Cards for each analysis type -->
                    <div id="toplines-card" class="analysis-card active">
                        <label for="topline-question" class="block text-sm font-medium text-gray-700">Select Question:</label>
                        <select id="topline-question" class="mt-1 block w-full pl-3 pr-10 py-2 text-base border-gray-300 rounded-md"></select>
                        <button @click="runTopline" class="mt-4 w-full bg-green-600 text-white font-bold py-2 px-4 rounded-lg hover:bg-green-700">Generate Topline</button>
                    </div>

                    <div id="crosstabs-card" class="analysis-card">
                         <div class="space-y-4">
                            <div>
                                <label for="crosstab-row" class="block text-sm font-medium text-gray-700">Row Variable (Banner):</label>
                                <select id="crosstab-row" class="mt-1 block w-full rounded-md"></select>
                            </div>
                            <div>
                                <label for="crosstab-col" class="block text-sm font-medium text-gray-700">Column Variable (Stub):</label>
                                <select id="crosstab-col" class="mt-1 block w-full rounded-md"></select>
                            </div>
                            <div id="crosstab-filters-container">
                                <h3 class="text-md font-semibold">Filters:</h3>
                                <div id="filters" class="mt-2 space-y-2"></div>
                                <button @click="addFilter" class="mt-2 text-sm text-blue-600 font-semibold">+ Add Filter</button>
                            </div>
                        </div>
                        <button @click="runCrosstab" class="mt-4 w-full bg-green-600 text-white font-bold py-2 px-4 rounded-lg hover:bg-green-700">Generate Crosstab</button>
                    </div>

                    <div id="advanced-card" class="analysis-card">
                        <select id="advanced-analysis-type" class="block w-full rounded-md">
                            <option value="anova">ANOVA</option>
                            <option value="regression">Linear Regression</option>
                            <option value="qualitative">Gemini Qualitative Analysis</option>
                        </select>
                        <div id="advanced-vars-container" class="mt-4 space-y-4"></div>
                        <button @click="runAdvanced" class="mt-4 w-full bg-green-600 text-white font-bold py-2 px-4 rounded-lg hover:bg-green-700">Run Analysis</button>
                    </div>
                    
                    <div id="bootstrap-card" class="analysis-card">
                        <div class="space-y-4">
                            <div>
                                <label for="bootstrap-question">Question:</label>
                                <select id="bootstrap-question" class="mt-1 block w-full rounded-md"></select>
                            </div>
                            <div>
                                <label for="bootstrap-response">Response:</label>
                                <select id="bootstrap-response" class="mt-1 block w-full rounded-md" disabled></select>
                            </div>
                            <div>
                                <label for="bootstrap-iterations">Simulations:</label>
                                <select id="bootstrap-iterations" class="mt-1 block w-full rounded-md">
                                    <option>500</option><option>1000</option><option>2500</option><option>5000</option>
                                </select>
                            </div>
                        </div>
                         <button @click="runBootstrap" class="mt-4 w-full bg-green-600 text-white font-bold py-2 px-4 rounded-lg hover:bg-green-700">Run Simulation</button>
                    </div>

                    <div id="summary-card" class="analysis-card">
                        <h3 class="text-lg font-semibold">Generate Summary</h3>
                        <p class="text-sm text-gray-600 mt-1">The AI will generate a narrative summary based on the analyses you've run during this session.</p>
                        <div class="mt-4 p-3 bg-gray-50 rounded-lg border">
                            <h4 class="text-sm font-semibold">Analyses to include:</h4>
                            <ul id="summary-analyses-list" class="text-xs text-gray-700 list-disc pl-5 mt-2 space-y-1">
                                <li>Run an analysis to add it here.</li>
                            </ul>
                        </div>
                        <button @click="runExecutiveSummary" class="mt-4 w-full bg-purple-600 text-white font-bold py-2 px-4 rounded-lg hover:bg-purple-700">Generate AI Summary</button>
                    </div>
                </div>
            </aside>

            <!-- Results Panel -->
            <main class="lg:col-span-8 bg-white p-6 rounded-2xl shadow-lg border border-gray-200 min-h-[600px]">
                 <div class="border-b pb-3 mb-4">
                     <h2 class="text-2xl font-bold"><span class="step-indicator">3.</span> View Results</h2>
                 </div>
                 <div id="results-container" class="prose max-w-none">
                    <div class="text-center text-gray-500 mt-16">
                        <svg class="mx-auto h-12 w-12 text-gray-400" fill="none" viewBox="0 0 24 24" stroke="currentColor" aria-hidden="true"><path vector-effect="non-scaling-stroke" stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M9 17v-2m3 2v-4m3 4v-6m2 10H7a2 2 0 01-2-2V7a2 2 0 012-2h5.586a1 1 0 01.707.293l5.414 5.414a1 1 0 01.293.707V19a2 2 0 01-2 2z" /></svg>
                        <h3 class="mt-2 text-sm font-medium text-gray-900">Awaiting Analysis</h3>
                        <p class="mt-1 text-sm text-gray-500">Load a dataset and run an analysis to see results here.</p>
                      </div>
                 </div>
            </main>
        </div>
    </div>
    
    <script>
        // Configure the PDF.js worker
        pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/2.11.338/pdf.worker.min.js';

        function pollingApp() {
            return {
                // --- State ---
                dataset: null, 
                currentChart: null,
                lastAnalysisData: null,
                sessionAnalyses: [],
                
                // UI State
                newDatasetName: '',
                surveyFile: null,
                dataFile: null,
                isLoading: false,
                loadStatus: '',
                datasetLoaded: false,

                // --- App Initialization ---
                init() {
                    this.addEventListeners();
                    console.log("Polling App Initialized");
                },

                // --- Event Listeners ---
                addEventListeners() {
                    const tabButtons = document.querySelectorAll('.tab-button');
                    const analysisCards = document.querySelectorAll('.analysis-card');
                    const surveyFileInput = document.getElementById('survey-file-upload');
                    const newDatasetInput = document.getElementById('new-dataset-name');
                    const dataUploadSection = document.getElementById('data-upload-section');
                    const dataUploadReset = document.getElementById('data-upload-reset');
                    const dataUploadResetButton = dataUploadReset.querySelector('button');

                    tabButtons.forEach(button => {
                        button.addEventListener('click', () => {
                            tabButtons.forEach(btn => btn.classList.remove('active'));
                            button.classList.add('active');
                            const tab = button.dataset.tab;
                            analysisCards.forEach(card => card.classList.toggle('active', card.id === `${tab}-card`));
                        });
                    });
                    
                    document.getElementById('bootstrap-question').addEventListener('change', (e) => this.populateBootstrapResponses(e.target.value));
                    document.getElementById('advanced-analysis-type').addEventListener('change', () => this.updateAdvancedVars());
                    document.getElementById('filters').addEventListener('change', (e) => {
                         if (e.target.classList.contains('filter-question')) this.populateFilterValues(e.target);
                    });
                     document.getElementById('filters').addEventListener('click', (e) => {
                        if(e.target.classList.contains('remove-filter-btn')) e.target.closest('.filter-row').remove();
                    });

                    // Inside addEventListeners()
                    this.setupDragAndDrop('survey-file-drop-area', 'survey-file-upload');
                    this.setupDragAndDrop('data-file-drop-area', 'data-file-upload');

                    // Auto-fill dataset name based on survey file name (for convenience, since the field is required and I'm annoyed at having to constantly type something in)
                    surveyFileInput.addEventListener('change', (e) => {
                        if (e.target.files.length > 0) {
                            const fileName = e.target.files[0].name;
                            const displayName = fileName.replace(/\.[^/.]+$/, "");
                            const newDatasetName = newDatasetInput.value.trim();
                            console.log("Selected survey file:", fileName, "display name:", displayName, "new dataset name:", newDatasetName);
                            if (!newDatasetName) {
                                newDatasetInput.value = displayName;
                                this.newDatasetName = displayName;
                            }
                        }
                    });

                    dataUploadResetButton.addEventListener('click', () => {
                        this.newDatasetName = '';
                        this.surveyFile = null;
                        this.dataFile = null;
                        newDatasetInput.value = '';
                        surveyFileInput.value = '';
                        dataUploadSection.classList.remove('hidden');
                        dataUploadReset.classList.add('hidden');
                    });
                },

                setupDragAndDrop(dropAreaId, inputId) {
                    const dropArea = document.getElementById(dropAreaId);
                    const fileInput = document.getElementById(inputId);

                    ['dragenter', 'dragover'].forEach(eventName => {
                        dropArea.addEventListener(eventName, (e) => {
                            e.preventDefault();
                            e.stopPropagation();
                            dropArea.classList.add('dragover');
                        });
                    });

                    ['dragleave', 'drop'].forEach(eventName => {
                        dropArea.addEventListener(eventName, (e) => {
                            e.preventDefault();
                            e.stopPropagation();
                            dropArea.classList.remove('dragover');
                        });
                    });

                    dropArea.addEventListener('drop', (e) => {
                        const files = e.dataTransfer.files;
                        if (files.length > 0) {
                            fileInput.files = files;
                            const event = new Event('change');
                            fileInput.dispatchEvent(event);
                        }
                    });
                },

                // --- Data Loading & Management ---
                async getSurveyTextFromFile(file) {
                    const extension = file.name.split('.').pop().toLowerCase();
                    const reader = new FileReader();

                    return new Promise((resolve, reject) => {
                        switch (extension) {
                            case 'txt':
                                reader.onload = (event) => resolve(event.target.result);
                                reader.onerror = (error) => reject(error);
                                reader.readAsText(file);
                                break;
                            
                            case 'docx':
                                reader.onload = async (event) => {
                                    try {
                                        const result = await mammoth.extractRawText({ arrayBuffer: event.target.result });
                                        resolve(result.value);
                                    } catch (error) {
                                        reject(error);
                                    }
                                };
                                reader.onerror = (error) => reject(error);
                                reader.readAsArrayBuffer(file);
                                break;

                            case 'pdf':
                                reader.onload = async (event) => {
                                    try {
                                        const pdf = await pdfjsLib.getDocument({ data: new Uint8Array(event.target.result) }).promise;
                                        let fullText = '';
                                        for (let i = 1; i <= pdf.numPages; i++) {
                                            const page = await pdf.getPage(i);
                                            const textContent = await page.getTextContent();
                                            const pageText = textContent.items.map(item => item.str).join(' ');
                                            fullText += pageText + 'n';
                                        }
                                        resolve(fullText);
                                    } catch (error) {
                                        reject(error);
                                    }
                                };
                                reader.onerror = (error) => reject(error);
                                reader.readAsArrayBuffer(file);
                                break;

                            default:
                                reject(new Error('Unsupported survey file format. Please use .txt, .docx, or .pdf'));
                        }
                    });
                },

                async handleLoadData() {
                    if (!this.surveyFile || !this.dataFile || !this.newDatasetName.trim()) {
                        this.loadStatus = 'Please provide a name and select both files.';
                        return;
                    }

                    const dataUploadSection = document.getElementById('data-upload-section');
                    const dataUploadReset = document.getElementById('data-upload-reset');

                    this.isLoading = true;
                    this.loadStatus = 'Processing files...';
                    dataUploadSection.classList.add('opacity-50', 'pointer-events-none');

                    try {
                        const surveyText = await this.getSurveyTextFromFile(this.surveyFile);
                        const surveyMap = this.parseSurveyText(surveyText);
                        
                        Papa.parse(this.dataFile, {
                            header: true,
                            skipEmptyLines: true,
                            complete: (results) => {
                                this.dataset = {
                                    name: this.newDatasetName.trim(),
                                    map: surveyMap,
                                    data: results.data,
                                    headers: results.meta.fields
                                };
                                this.loadStatus = `Loaded "${this.dataset.name}" with ${results.data.length} responses.`;
                                this.datasetLoaded = true;
                                this.sessionAnalyses = []; // Reset session
                                this.updateSummaryList();
                                this.populateAllSelects();
                                this.newDatasetName = '';
                                this.surveyFile = null;
                                this.dataFile = null;
                                document.getElementById('survey-file-upload').value = '';
                                document.getElementById('data-file-upload').value = '';
                            }
                        });
                    } catch (error) {
                        this.loadStatus = `Error: ${error.message}`;
                        dataUploadSection.classList.remove('opacity-50', 'pointer-events-none');
                    } finally {
                        this.isLoading = false;
                        dataUploadSection.classList.remove('opacity-50', 'pointer-events-none');
                        dataUploadSection.classList.add('hidden');
                        dataUploadReset.classList.remove('hidden');
                    }
                },

                parseSurveyText(text) {
                    const lines = text.split('\n').filter(line => line.trim() !== '');
                    const map = {};
                    let currentQ = null;
                    let fullQuestion = '';
                    let terminated = false;
                    // ToDo: handle multi-line questions (e.g. "1. What is your age?\n (Please specify in years)")
                    lines.forEach(line => {
                        line = line.trim();
                        // const qMatch = line.match(/^\s*([a-zA-Z0-9_ ]+)[\.]\s*(.+)/);
                        const qMatch = line.match(/^\s*([Qq]?\d+)[\.]\s*(.+)/);
                        const aMatch = line.match(/^\s*(\d+)\.?\s*(.*)/);

                        if (qMatch) {
                            // console.log("Found question:", qMatch[1], qMatch[2]);
                            currentQ = qMatch[1];
                            map[currentQ] = { question: qMatch[2], answers: {}, isOpenEnded: false };
                            terminated = false;
                            fullQuestion = qMatch[2] + ' ';
                        } else if (aMatch && currentQ) {
                            // console.log("Found answer for", currentQ, ":", aMatch[1], aMatch[2]);
                            // handle case where string is "01", but we want "1" as the code
                            const answerCode = aMatch[1].replace(/^0+/, '');
                            map[currentQ].answers[answerCode] = aMatch[2];
                        } else {
                            if(line == '') terminated = true;
                            if(currentQ && !terminated) {
                                fullQuestion += line + ' ';
                                map[currentQ].question = fullQuestion.trim();
                            }
                        }
                    });
                    
                    for (const qCode in map) {
                        if (Object.keys(map[qCode].answers).length === 0) {
                            map[qCode].isOpenEnded = true;
                        }
                    }
                    console.log("Parsed Survey Map:", map);
                    return map;
                },

                populateAllSelects() {
                    if (!this.dataset) return;
                    const surveyMap = this.dataset.map;
                    const questionOptions = Object.keys(surveyMap).map(qCode => `<option value="${qCode}">${qCode}: ${surveyMap[qCode].question}</option>`).join('');
                    
                    document.querySelectorAll('#topline-question, #crosstab-row, #crosstab-col, #bootstrap-question').forEach(s => s.innerHTML = questionOptions);
                    
                    this.updateAdvancedVars();
                    this.populateBootstrapResponses(document.getElementById('bootstrap-question').value);
                },
                
                populateBootstrapResponses(qCode) {
                    if (!this.dataset || !qCode) return;
                    const question = this.dataset.map[qCode];
                    const select = document.getElementById('bootstrap-response');
                    if (question && question.answers && Object.keys(question.answers).length > 0) {
                        select.innerHTML = Object.entries(question.answers).map(([code, text]) => `<option value="${code}">${text}</option>`).join('');
                        select.disabled = false;
                    } else {
                        select.innerHTML = '<option>Open-ended question selected</option>';
                        select.disabled = true;
                    }
                },

                addFilter() {
                    const filterDiv = document.createElement('div');
                    filterDiv.className = 'filter-row flex items-center gap-2';
                    filterDiv.innerHTML = `
                        <select class="filter-question mt-1 block w-1/2 rounded-md"></select>
                        <select class="filter-value mt-1 block w-1/2 rounded-md" disabled></select>
                        <button class="remove-filter-btn text-red-500 hover:text-red-700 font-bold text-lg">&times;</button>
                    `;
                    document.getElementById('filters').appendChild(filterDiv);
                    const newQuestionSelect = filterDiv.querySelector('.filter-question');
                    const surveyMap = this.dataset.map;
                    newQuestionSelect.innerHTML = '<option value="">Select filter...</option>' + Object.keys(surveyMap).map(qCode => `<option value="${qCode}">${qCode}: ${surveyMap[qCode].question}</option>`).join('');
                },

                populateFilterValues(questionSelect) {
                    const surveyMap = this.dataset.map;
                    const questionCode = questionSelect.value;
                    const valueSelect = questionSelect.nextElementSibling;
                    if (surveyMap[questionCode] && surveyMap[questionCode].answers && Object.keys(surveyMap[questionCode].answers).length > 0) {
                        valueSelect.innerHTML = Object.entries(surveyMap[questionCode].answers).map(([code, text]) => `<option value="${code}">${text}</option>`).join('');
                        valueSelect.disabled = false;
                    } else {
                        valueSelect.innerHTML = '';
                        valueSelect.disabled = true;
                    }
                },

                updateAdvancedVars() {
                    const type = document.getElementById('advanced-analysis-type').value;
                    const advVarsContainer = document.getElementById('advanced-vars-container');
                    advVarsContainer.innerHTML = '';
                    if (!this.dataset) return;
                    const surveyMap = this.dataset.map;

                    const createSelect = (id, label, options, multiple=false) => `<label for="${id}" class="block text-sm font-medium text-gray-700">${label}</label><select id="${id}" class="mt-1 block w-full rounded-md" ${multiple ? 'multiple' : ''}>${options}</select>`;
                    const numericOptions = Object.keys(surveyMap).filter(q => surveyMap[q].isOpenEnded).map(q => `<option value="${q}">${q}: ${surveyMap[q].question}</option>`).join('');
                    const categoricalOptions = Object.keys(surveyMap).filter(q => !surveyMap[q].isOpenEnded).map(q => `<option value="${q}">${q}: ${surveyMap[q].question}</option>`).join('');
                    const verbatimOptions = Object.keys(surveyMap).filter(q => surveyMap[q].isOpenEnded).map(q => `<option value="${q}">${q}: ${surveyMap[q].question}</option>`).join('');

                    if (type === 'anova') {
                        advVarsContainer.innerHTML = createSelect('anova-group', 'Grouping Variable (Categorical):', categoricalOptions) + createSelect('anova-value', 'Value Variable (Numeric):', numericOptions);
                    } else if (type === 'regression') {
                         advVarsContainer.innerHTML = createSelect('reg-dependent', 'Dependent Variable (Numeric):', numericOptions) + createSelect('reg-independent', 'Independent Variables (Numeric):', numericOptions, true);
                    } else if (type === 'qualitative') {
                        advVarsContainer.innerHTML = createSelect('qual-verbatim', 'Select Open-Ended Question:', verbatimOptions) + `<p class="text-xs text-gray-500 mt-2">Note: This will send up to 100 verbatims to the Gemini API for analysis.</p>`;
                    }
                },

                // --- Analysis Functions ---
                runAdvanced() {
                    const type = document.getElementById('advanced-analysis-type').value;
                    if (type === 'anova') this.runAnova();
                    if (type === 'regression') this.runRegression();
                    if (type === 'qualitative') this.runGeminiQualitative();
                },

                runTopline() {
                    const qCode = document.getElementById('topline-question').value;
                    if (!qCode) return;
                    const questionInfo = this.dataset.map[qCode];
                    const counts = {};
                    let totalRespondents = 0;

                    this.dataset.data.forEach(row => {
                        const response = row[qCode];
                        if (response) {
                            counts[response] = (counts[response] || 0) + 1;
                            totalRespondents++;
                        }
                    });

                    let tableHtml = `<table class="w-full text-sm text-left text-gray-500"><thead><tr class="text-xs text-gray-700 uppercase bg-gray-50"><th class="px-6 py-3">Response</th><th class="px-6 py-3">Count</th><th class="px-6 py-3">Percentage</th></tr></thead><tbody>`;
                    const labels = [];
                    const dataPoints = [];
                    const analysisDataPoints = {};
                    
                    Object.entries(counts).sort(([a], [b]) => a - b).forEach(([code, count]) => {
                        const percentage = totalRespondents > 0 ? ((count / totalRespondents) * 100) : 0;
                        const label = questionInfo.answers[code] || `Code ${code}`;
                        if(!questionInfo.answers[code]) {
                            console.warn(`Warning: No label found for code ${code} in question ${qCode}`, questionInfo);
                        }
                        labels.push(label);
                        dataPoints.push(count);
                        analysisDataPoints[label] = percentage.toFixed(1);
                        tableHtml += `<tr class="bg-white border-b"><td class="px-6 py-4">${label}</td><td class="px-6 py-4">${count}</td><td class="px-6 py-4">${percentage.toFixed(1)}%</td></tr>`;
                    });
                    tableHtml += `</tbody></table>`;

                    const chartData = { type: 'bar', data: { labels: labels, datasets: [{ label: `Count for ${qCode}`, data: dataPoints, backgroundColor: 'rgba(59, 130, 246, 0.5)' }] }, options: { indexAxis: 'y' } };
                    const title = `Topline for: ${questionInfo.question}`;
                    const analysisData = { type: 'topline', question: questionInfo.question, results: analysisDataPoints };
                    this.renderResults(title, tableHtml, chartData, analysisData);
                },

                runCrosstab() {
                    const rowVar = document.getElementById('crosstab-row').value;
                    const colVar = document.getElementById('crosstab-col').value;
                     if (!rowVar || !colVar) return;

                    const filters = Array.from(document.querySelectorAll('.filter-row')).map(row => ({
                        q: row.querySelector('.filter-question').value,
                        v: row.querySelector('.filter-value').value
                    })).filter(f => f.q && f.v);

                    let filteredData = this.dataset.data.filter(row => filters.every(f => row[f.q] === f.v));
                    
                    const rowInfo = this.dataset.map[rowVar];
                    const colInfo = this.dataset.map[colVar];
                    const rowCodes = Object.keys(rowInfo.answers);
                    const colCodes = Object.keys(colInfo.answers);
                    
                    const counts = {};
                    rowCodes.forEach(r => { counts[r] = {}; colCodes.forEach(c => counts[r][c] = 0); });

                    filteredData.forEach(dataRow => {
                        const rVal = dataRow[rowVar];
                        const cVal = dataRow[colVar];
                        if (rVal && cVal && counts[rVal] && counts[rVal][cVal] !== undefined) {
                            counts[rVal][cVal]++;
                        }
                    });

                    let tableHtml = `<table class="w-full text-sm"><thead><tr class="text-xs uppercase bg-gray-50"><th class="px-6 py-3">${colInfo.question}</th>`;
                    rowCodes.forEach(rCode => { tableHtml += `<th class="px-6 py-3 text-center">${rowInfo.answers[rCode]}</th>`; });
                    tableHtml += '</tr></thead><tbody>';
                    colCodes.forEach(cCode => {
                        tableHtml += `<tr class="bg-white border-b"><td class="px-6 py-4 font-medium">${colInfo.answers[cCode]}</td>`;
                        rowCodes.forEach(rCode => { tableHtml += `<td class="px-6 py-4 text-center">${counts[rCode][cCode]}</td>`; });
                        tableHtml += `</tr>`;
                    });
                    tableHtml += '</tbody></table>';

                    const chartDatasets = colCodes.map((cCode, i) => ({ 
                        label: colInfo.answers[cCode], 
                        data: rowCodes.map(rCode => counts[rCode][cCode]), 
                        backgroundColor: `hsl(${i * 60}, 70%, 60%)` 
                    }));
                    const chartData = { type: 'bar', data: { labels: rowCodes.map(rCode => rowInfo.answers[rCode]), datasets: chartDatasets }, options: { scales: { x: { stacked: true }, y: { stacked: true } } } };
                    const title = `Crosstab: ${rowInfo.question} by ${colInfo.question}`;
                    const analysisData = { type: 'crosstab', rowVar: rowInfo.question, colVar: colInfo.question, results: chartDatasets };
                    this.renderResults(title, tableHtml, chartData, analysisData);
                },

                runAnova() {
                    const groupVar = document.getElementById('anova-group').value;
                    const valueVar = document.getElementById('anova-value').value;
                    if (!groupVar || !valueVar) return;

                    const groups = {};
                    this.dataset.data.forEach(row => {
                        const group = row[groupVar];
                        const value = parseFloat(row[valueVar]);
                        if (group && !isNaN(value)) {
                            if (!groups[group]) groups[group] = [];
                            groups[group].push(value);
                        }
                    });

                    const groupArrays = Object.values(groups).filter(arr => arr.length > 0);
                    if (groupArrays.length < 2) {
                        this.renderResults('ANOVA Error', '<p>Need at least two groups with data to perform ANOVA.</p>');
                        return;
                    }

                    const fStat = jStat.anova.oneway(groupArrays).F;
                    const dfBetween = groupArrays.length - 1;
                    const dfWithin = groupArrays.reduce((acc, arr) => acc + arr.length, 0) - groupArrays.length;
                    const pValue = 1 - jStat.centralF.cdf(fStat, dfBetween, dfWithin);

                    let content = `<p>ANOVA tests if there is a significant difference in the mean of '${this.dataset.map[valueVar].question}' across different groups of '${this.dataset.map[groupVar].question}'.</p>
                        <table class="w-full mt-4 text-sm">
                            <tr class="border-b"><td class="font-semibold p-2">F-statistic:</td><td class="p-2">${fStat.toFixed(4)}</td></tr>
                            <tr class="border-b"><td class="font-semibold p-2">P-value:</td><td class="p-2">${pValue.toFixed(4)}</td></tr>
                        </table>
                        <p class="mt-4 text-sm">${pValue < 0.05 ? '<strong>Conclusion:</strong> The result is statistically significant (p < 0.05). The means of the groups are likely different.' : '<strong>Conclusion:</strong> The result is not statistically significant (p >= 0.05). There is no strong evidence that the means of the groups are different.'}</p>`;
                    
                    const groupInfo = this.dataset.map[groupVar];
                    const chartLabels = Object.keys(groups).filter(k => groups[k].length > 0).map(k => groupInfo.answers[k] || k);
                    const means = groupArrays.map(arr => ss.mean(arr));
                    const chartData = { type: 'bar', data: { labels: chartLabels, datasets: [{ label: `Mean of ${valueVar}`, data: means, backgroundColor: 'rgba(59, 130, 246, 0.5)' }] }, options: { scales: { y: { beginAtZero: true } } } };
                    
                    const analysisData = {
                        type: 'anova',
                        fStat: fStat,
                        pValue: pValue,
                        groupVar: this.dataset.map[groupVar].question,
                        valueVar: this.dataset.map[valueVar].question
                    };
                    this.renderResults('ANOVA Results', content, chartData, analysisData);
                },

                runRegression() {
                    const depVar = document.getElementById('reg-dependent').value;
                    const indepVars = Array.from(document.getElementById('reg-independent').selectedOptions).map(opt => opt.value);
                    if (!depVar || indepVars.length === 0) return;

                    let tableHtml = `<table class="w-full mt-4 text-sm"><thead class="bg-gray-50"><tr><th class="p-2 text-left">Independent Variable</th><th class="p-2 text-left">Coefficient (m)</th><th class="p-2 text-left">Intercept (b)</th><th class="p-2 text-left">R-squared</th></tr></thead><tbody>`;

                    const chartDatasets = [];
                    const modelResults = [];
                    indepVars.forEach((iv, i) => {
                        const simpleData = this.dataset.data
                            .map(row => [parseFloat(row[iv]), parseFloat(row[depVar])])
                            .filter(p => !isNaN(p[0]) && !isNaN(p[1]));
                        if (simpleData.length < 2) return;

                        const model = ss.linearRegression(simpleData);
                        const r2 = ss.rSquared(simpleData, ss.linearRegressionLine(model));
                        tableHtml += `<tr class="border-b"><td class="p-2">${this.dataset.map[iv].question}</td><td class="p-2">${model.m.toFixed(4)}</td><td class="p-2">${model.b.toFixed(4)}</td><td class="p-2">${r2.toFixed(4)}</td></tr>`;
                        
                        modelResults.push({
                            indepVar: this.dataset.map[iv].question,
                            coefficient: model.m,
                            rSquared: r2
                        });

                        if (i === 0) { // Only plot the first selected independent variable for clarity
                            chartDatasets.push({ type: 'scatter', label: `Data for ${iv}`, data: simpleData.map(p => ({x: p[0], y: p[1]})), backgroundColor: 'rgba(59, 130, 246, 0.5)' });
                            const line = ss.linearRegressionLine(model);
                            const xExtent = ss.extent(simpleData.map(p => p[0]));
                            chartDatasets.push({ type: 'line', label: `Regression Line for ${iv}`, data: [{x: xExtent[0], y: line(xExtent[0])}, {x: xExtent[1], y: line(xExtent[1])}], borderColor: 'rgba(239, 68, 68, 1)', fill: false, borderWidth: 2 });
                        }
                    });
                    tableHtml += `</tbody></table>`;
                    
                    const analysisData = {
                        type: 'regression',
                        depVar: this.dataset.map[depVar].question,
                        models: modelResults
                    };

                    const chartData = { data: { datasets: chartDatasets }, options: { scales: { x: { title: { display: true, text: indepVars.length > 0 ? this.dataset.map[indepVars[0]].question : '' } }, y: { title: { display: true, text: this.dataset.map[depVar].question } } } } };
                    this.renderResults('Linear Regression Results', tableHtml, chartData, analysisData);
                },

                runBootstrap() {
                    const qCode = document.getElementById('bootstrap-question').value;
                    const responseCode = document.getElementById('bootstrap-response').value;
                    const iterations = parseInt(document.getElementById('bootstrap-iterations').value);
                    if (!qCode || !responseCode) return;

                    this.renderResults('Running Bootstrap...', `<div class="flex items-center gap-4"><div class="spinner"></div><p>Simulating...</p></div>`);
                    
                    setTimeout(() => { // Use setTimeout to allow UI to update
                        const results = [];
                        const n = this.dataset.data.length;
                        for (let i = 0; i < iterations; i++) {
                            let resampleCount = 0;
                            for (let j = 0; j < n; j++) {
                                const randomRow = this.dataset.data[Math.floor(Math.random() * n)];
                                if (randomRow[qCode] === responseCode) resampleCount++;
                            }
                            results.push((resampleCount / n) * 100);
                        }
                        
                        const mean = ss.mean(results);
                        const sorted = [...results].sort((a, b) => a - b);
                        const ci_lower = ss.quantile(sorted, 0.025);
                        const ci_upper = ss.quantile(sorted, 0.975);
                        
                        const originalCount = this.dataset.data.filter(row => row[qCode] === responseCode).length;
                        const originalPercent = ((originalCount / n) * 100).toFixed(1);

                        const content = `<p><strong>Original Result:</strong> ${originalPercent}%</p>
                            <h4 class="font-bold mt-4">Simulation Summary (${iterations} iterations):</h4><ul>
                            <li><strong>Average:</strong> ${mean.toFixed(2)}%</li>
                            <li><strong>95% Confidence Interval:</strong> [${ci_lower.toFixed(2)}% - ${ci_upper.toFixed(2)}%]</li></ul>`;
                        
                        const histogram = results.reduce((acc, res) => {
                            const bin = Math.round(res * 2) / 2; // Bins of 0.5%
                            acc[bin] = (acc[bin] || 0) + 1;
                            return acc;
                        }, {});
                        const chartLabels = Object.keys(histogram).sort((a,b)=> a-b).map(k => `${k}%`);
                        const chartPoints = Object.keys(histogram).sort((a,b)=> a-b).map(k => histogram[k]);
                        const chartData = { type: 'bar', data: { labels: chartLabels, datasets: [{ label: 'Frequency of Result', data: chartPoints, backgroundColor: 'rgba(22, 163, 74, 0.5)' }] } };
                        const questionText = this.dataset.map[qCode].answers[responseCode];
                        this.renderResults(`Bootstrap Simulation for "${questionText}"`, content, chartData);
                    }, 50);
                },
                
                async runGeminiQualitative() {
                    const qCode = document.getElementById('qual-verbatim').value;
                    if (!qCode) return;

                    const questionText = this.dataset.map[qCode].question;
                    const verbatims = this.dataset.data.map(row => row[qCode]).filter(Boolean).slice(0, 100);
                    
                    if (verbatims.length === 0) {
                        this.renderResults(`Qualitative Analysis for "${questionText}"`, '<p>No responses found for this question.</p>');
                        return;
                    }

                    this.renderResults('Gemini Qualitative Analysis', `<div class="flex items-center gap-4"><div class="spinner"></div><p>Analyzing with Gemini...</p></div>`);
                    
                    const userQuery = `Analyze these ${verbatims.length} responses to the survey question: "${questionText}". nnResponses:n- ${verbatims.join('n- ')}nnProvide a summary including: the main themes, the overall sentiment, and a few illustrative quotes that represent the key themes. Format the entire output using Markdown.`;
                    const systemPrompt = "You are a world-class public opinion research analyst. Your task is to summarize open-ended survey responses clearly and concisely for a report.";
                    
                    try {
                        const text = await this.callGeminiAPI(userQuery, systemPrompt);
                        let htmlContent = text
                            .replace(/## (.*)/g, '<h4 class="font-bold mt-4">$1</h4>')
                            .replace(/\*\*([^*]+)\*\*/g, '<strong>$1</strong>')
                            .replace(/\* \s*(.*)/g, '<li class="ml-5 list-disc">$1</li>')
                            .replace(/\n/g, '<br>');
                        this.renderResults(`Gemini Analysis for "${questionText}"`, htmlContent);
                    } catch (e) { 
                        this.renderResults('Gemini Analysis Error', `<p class="text-red-500">${e.message}</p>`); 
                    }
                },

                async explainResult() {
                    if (!this.lastAnalysisData) return;

                    const container = document.getElementById('ai-explanation-container');
                    container.innerHTML = `<div class="flex items-center gap-4"><div class="spinner"></div><p>Asking Gemini for an explanation...</p></div>`;

                    const { type, ...data } = this.lastAnalysisData;
                    let userQuery = '';
                    const systemPrompt = "You are a helpful statistics expert. Explain the following statistical results in plain, easy-to-understand English for someone who is not a statistician. Focus on the practical meaning and conclusion. Format the output using Markdown.";

                    if (type === 'anova') {
                        userQuery = `An ANOVA test was performed.
                        - The grouping variable was: "${data.groupVar}"
                        - The value being measured was: "${data.valueVar}"
                        - The F-statistic is: ${data.fStat.toFixed(4)}
                        - The P-value is: ${data.pValue.toFixed(4)}

                        Explain what this result means. Is there a statistically significant difference between the groups? What is the key takeaway?`;
                    } else if (type === 'regression') {
                        const modelsText = data.models.map(m => `- For the independent variable "${m.indepVar}", the coefficient is ${m.coefficient.toFixed(4)} and the R-squared is ${m.rSquared.toFixed(4)}.`).join('n');
                        userQuery = `A linear regression analysis was performed.
                        - The dependent variable (the one we want to predict) is: "${data.depVar}"
                        - The results for the independent variables are:
                        ${modelsText}

                        Explain what these coefficients and R-squared values mean in a simple way. How do the independent variables relate to the dependent variable?`;
                    }

                    if (!userQuery) {
                        container.innerHTML = '<p class="text-red-500">Could not generate explanation for this analysis type.</p>';
                        return;
                    }
                    
                    try {
                        const text = await this.callGeminiAPI(userQuery, systemPrompt);
                         let htmlContent = text
                            .replace(/## (.*)/g, '<h4 class="font-bold mt-4">$1</h4>')
                            .replace(/\*\*([^*]+)\*\*/g, '<strong>$1</strong>')
                            .replace(/\* \s*(.*)/g, '<li class="ml-5 list-disc">$1</li>')
                            .replace(/\n/g, '<br>');
                        container.innerHTML = htmlContent;
                    } catch (e) {
                         container.innerHTML = `<p class="text-red-500">${e.message}</p>`;
                    }
                },
                
                async runExecutiveSummary() {
                    if (this.sessionAnalyses.length === 0) {
                        this.renderResults('Executive Summary', '<p>No analyses have been run in this session. Please run at least one analysis to generate a summary.</p>');
                        return;
                    }

                    this.renderResults('Executive Summary', `<div class="flex items-center gap-4"><div class="spinner"></div><p>Synthesizing results with Gemini...</p></div>`);

                    let analysisContext = "Here are the key findings from a recent survey analysis:\n\n";
                    this.sessionAnalyses.forEach(analysis => {
                        analysisContext += `Analysis Title: ${analysis.title}\n`;
                        if (analysis.data.type === 'topline') {
                            const results = Object.entries(analysis.data.results).map(([key, value]) => `- ${key}: ${value}%`).join('\n');
                            analysisContext += `Results:\n${results}\n\n`;
                        } else if (analysis.data.type === 'anova') {
                            analysisContext += `- A test was run to see if the average of "${analysis.data.valueVar}" differs across groups of "${analysis.data.groupVar}".\n- The p-value was ${analysis.data.pValue.toFixed(4)}.n- This result is ${analysis.data.pValue < 0.05 ? 'statistically significant' : 'not statistically significant'}.\n\n`;
                        } else if (analysis.data.type === 'regression') {
                            analysisContext += `- A regression was run to predict "${analysis.data.depVar}".\n`;
                            const modelsText = analysis.data.models.map(m => `  - The variable "${m.indepVar}" has a coefficient of ${m.coefficient.toFixed(4)} and an R-squared of ${m.rSquared.toFixed(4)}.`).join('\n');
                            analysisContext += `${modelsText}\n\n`;
                        } else if (analysis.data.type === 'crosstab') {
                            // analysisContext += `- A crosstab was created between "${analysis.data.rowVar}" and "${analysis.data.colVar}".\n\n`; // this is just a repeat of the title, so it is not needed.
                            const results = analysis.data.results.map(ds => `  - ${ds.label}: ${ds.data.join(', ')}`).join('\n');
                            analysisContext += `Results:\n${results}\n\n`;
                        }
                    });

                    const userQuery = `Based on the following data points from a survey analysis, write a concise executive summary in a narrative format. Synthesize the findings into a cohesive story about the data, highlighting the most important patterns or conclusions. \n\n${analysisContext}`;
                    const systemPrompt = "You are a senior public opinion analyst writing the executive summary for a polling memo. Your tone should be objective and insightful. Format the output using Markdown.";

                     try {
                        const text = await this.callGeminiAPI(userQuery, systemPrompt);
                         let htmlContent = text
                            .replace(/## (.*)/g, '<h3 class="font-bold mt-4">$1</h3>')
                            .replace(/\*\*([^*]+)\*\*/g, '<strong>$1</strong>')
                            .replace(/\* \s*(.*)/g, '<li class="ml-5 list-disc">$1</li>')
                            .replace(/\n/g, '<br>');
                        this.renderResults(`AI Executive Summary`, htmlContent);
                    } catch (e) {
                        let htmlContent = e.message
                            .replace(/## (.*)/g, '<h3 class="font-bold mt-4">$1</h3>')
                            .replace(/\*\*([^*]+)\*\*/g, '<strong>$1</strong>')
                            .replace(/\* \s*(.*)/g, '<li class="ml-5 list-disc">$1</li>')
                            .replace(/\n/g, '<br>');
                         this.renderResults(`Executive Summary Error`, `<div class="error-message">${htmlContent}</div>`);
                    }
                },

                async callGeminiAPI(userQuery, systemPrompt) {
                    const apiKey = ""; 
                    if (!apiKey) throw new Error("## Gemini API key is not set. \nHere is the query that would have been executed: \n" + userQuery);

                    const apiUrl = `https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash-preview-05-20:generateContent?key=${apiKey}`;

                    const payload = { 
                        contents: [{ parts: [{ text: userQuery }] }], 
                        systemInstruction: { parts: [{ text: systemPrompt }] } 
                    };
                    const response = await fetch(apiUrl, { 
                        method: 'POST', 
                        headers: { 'Content-Type': 'application/json' }, 
                        body: JSON.stringify(payload) 
                    });

                    if (!response.ok) { 
                        const error = await response.json(); 
                        throw new Error(`API Error: ${error.error.message}`); 
                    }

                    const result = await response.json();
                    const text = result.candidates?.[0]?.content?.parts?.[0]?.text;

                    if (text) {
                        return text;
                    } else { 
                        throw new Error("No text returned from API."); 
                    }
                },

                updateSummaryList() {
                    const listEl = document.getElementById('summary-analyses-list');
                    if (this.sessionAnalyses.length === 0) {
                        listEl.innerHTML = '<li>Run an analysis to add it here.</li>';
                    } else {
                        listEl.innerHTML = this.sessionAnalyses.map(a => `<li>${a.title}</li>`).join('');
                    }
                },

                // --- Utility & Rendering ---
                renderResults(title, content, chartData = null, analysisData = null) {
                    if (this.currentChart) { this.currentChart.destroy(); }
                    
                    if (analysisData) {
                        this.lastAnalysisData = { ...analysisData, title }; // Add title to the saved data
                        if (!this.sessionAnalyses.some(a => a.title === title)) {
                            this.sessionAnalyses.push({ title, data: analysisData });
                            this.updateSummaryList();
                        }
                    } else { 
                        this.lastAnalysisData = null; // Clear if it's a non-savable analysis like a summary
                    }

                    const resultsContainer = document.getElementById('results-container');
                    let explainButtonHtml = '';
                    if (analysisData && (analysisData.type === 'anova' || analysisData.type === 'regression')) {
                        explainButtonHtml = `
                            <div class="mt-6">
                                <button @click="explainResult" class="bg-indigo-600 text-white font-semibold py-2 px-4 rounded-lg hover:bg-indigo-700 text-sm transition-colors">
                                    <svg xmlns="http://www.w3.org/2000/svg" class="h-5 w-5 inline-block -mt-1 mr-1" viewBox="0 0 20 20" fill="currentColor"><path fill-rule="evenodd" d="M18 10a8 8 0 11-16 0 8 8 0 0116 0zm-8-3a1 1 0 00-.867.5 1 1 0 11-1.731-1A3 3 0 0110 4a3 3 0 013 3c0 1.5-1.08 2.75-2.5 3.25V14a1 1 0 11-2 0v-1.5A2.5 2.5 0 0110 10V7z" clip-rule="evenodd" /><path d="M10 16a1 1 0 100-2 1 1 0 000 2z" /></svg>
                                    Explain Result with AI
                                </button>
                                <div id="ai-explanation-container" class="mt-4 p-4 bg-gray-50 rounded-lg text-sm border"></div>
                            </div>
                        `;
                    }
                    
                    let chartHtml = chartData ? '<div class="mt-8"><canvas id="results-chart"></canvas></div>' : '';
                    resultsContainer.innerHTML = `<h3 class="text-xl font-bold mb-4">${title}</h3><div class="overflow-x-auto">${content}</div>${explainButtonHtml}${chartHtml}`;

                    if (chartData) {
                        const ctx = document.getElementById('results-chart').getContext('2d');
                        this.currentChart = new Chart(ctx, chartData);
                    }
                }
            };
        }
        window.pollingApp = pollingApp;
    </script>
</body>
</html>