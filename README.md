
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>5G Coverage Calculator - Fully Enhanced</title>
    <script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
    <script src="https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js"></script>
    <script src="https://cdnjs.cloudflare.com/ajax/libs/html2canvas/1.4.1/html2canvas.min.js"></script>
    <style>
        :root {
            --bg-dark: #121212;
            --bg-darker: #0a0a0a;
            --text-light: #e0e0e0;
            --text-secondary: #a0a0a0;
            --accent: #6200ee;
            --accent-dark: #3700b3;
            --success: #00c853;
            --warning: #ff9800;
            --danger: #ff5252;
            --table-header: #1e1e1e;
            --table-row: #252525;
            --table-border: #333;
            --info-bg: #1e1e1e;
            --info-border: #333;
        }
        
        * {
            margin: 0;
            padding: 0;
            box-sizing: border-box;
            font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
        }
        
        body {
            background-color: var(--bg-dark);
            color: var(--text-light);
            line-height: 1.6;
            padding: 20px;
            min-height: 100vh;
        }
        
        .container {
            max-width: 1400px;
            margin: 0 auto;
        }
        
        header {
            text-align: center;
            margin-bottom: 30px;
            padding: 20px 0;
        }
        
        h1 {
            font-size: 2.8rem;
            margin-bottom: 10px;
            background: linear-gradient(90deg, var(--accent), #4a00e0);
            -webkit-background-clip: text;
            background-clip: text;
            color: transparent;
            text-shadow: 0 2px 10px rgba(100, 0, 200, 0.2);
        }
        
        .subtitle {
            font-size: 1.2rem;
            color: var(--text-secondary);
            max-width: 800px;
            margin: 0 auto;
        }
        
        .app-container {
            display: grid;
            grid-template-columns: 1fr 1fr;
            gap: 25px;
        }
        
        @media (max-width: 900px) {
            .app-container {
                grid-template-columns: 1fr;
            }
        }
        
        .card {
            background-color: var(--bg-darker);
            border-radius: 12px;
            box-shadow: 0 10px 30px rgba(0, 0, 0, 0.5);
            overflow: hidden;
            border: 1px solid #2d2d2d;
        }
        
        .card-header {
            background: linear-gradient(135deg, var(--accent-dark), var(--accent));
            padding: 18px 25px;
            font-size: 1.4rem;
            font-weight: 600;
        }
        
        .card-body {
            padding: 25px;
        }
        
        .form-group {
            margin-bottom: 20px;
        }
        
        label {
            display: block;
            margin-bottom: 8px;
            font-weight: 500;
            color: var(--text-secondary);
        }
        
        input, select {
            width: 100%;
            padding: 14px;
            background-color: #1e1e1e;
            border: 1px solid #333;
            border-radius: 8px;
            color: var(--text-light);
            font-size: 1rem;
            transition: all 0.3s;
        }
        
        input:focus, select:focus {
            outline: none;
            border-color: var(--accent);
            box-shadow: 0 0 0 3px rgba(100, 0, 200, 0.2);
        }
        
        .input-grid {
            display: grid;
            grid-template-columns: 1fr 1fr;
            gap: 15px;
        }
        
        @media (max-width: 600px) {
            .input-grid {
                grid-template-columns: 1fr;
            }
        }
        
        .btn {
            background: linear-gradient(135deg, var(--accent-dark), var(--accent));
            color: white;
            border: none;
            padding: 14px 25px;
            font-size: 1.1rem;
            border-radius: 8px;
            cursor: pointer;
            width: 100%;
            font-weight: 600;
            transition: all 0.3s;
            display: flex;
            align-items: center;
            justify-content: center;
            gap: 10px;
            box-shadow: 0 4px 15px rgba(100, 0, 200, 0.3);
        }
        
        .btn:hover {
            transform: translateY(-2px);
            box-shadow: 0 6px 20px rgba(100, 0, 200, 0.4);
            background: linear-gradient(135deg, #3700b3, #6200ee);
        }
        
        .btn:active {
            transform: translateY(0);
        }
        
        .btn-export {
            background: linear-gradient(135deg, #004d40, #00897b);
            margin-top: 10px;
            box-shadow: 0 4px 15px rgba(0, 137, 123, 0.3);
        }
        
        .btn-export:hover {
            background: linear-gradient(135deg, #00695c, #00acc1);
            box-shadow: 0 6px 20px rgba(0, 137, 123, 0.4);
        }
        
        .btn-container {
            display: flex;
            gap: 15px;
            margin-top: 20px;
            flex-wrap: wrap;
        }
        
        .results-grid {
            display: grid;
            grid-template-columns: repeat(auto-fill, minmax(300px, 1fr));
            gap: 20px;
            margin-top: 25px;
        }
        
        .result-card {
            background: #1e1e1e;
            border-radius: 10px;
            padding: 20px;
            border-left: 4px solid var(--accent);
        }
        
        .result-title {
            font-size: 1.1rem;
            color: var(--text-secondary);
            margin-bottom: 8px;
            display: flex;
            align-items: center;
            gap: 8px;
        }
        
        .result-value {
            font-size: 1.6rem;
            font-weight: 700;
            color: white;
        }
        
        .result-value.bold {
            font-size: 2rem;
        }
        
        .calculation-steps {
            background: #1e1e1e;
            border-radius: 10px;
            padding: 20px;
            margin-top: 25px;
            border-left: 4px solid var(--warning);
        }
        
        .step-title {
            font-size: 1.3rem;
            margin-bottom: 15px;
            color: var(--warning);
            display: flex;
            align-items: center;
            gap: 10px;
        }
        
        .step-content {
            background: #252525;
            border-radius: 8px;
            padding: 15px;
            margin-bottom: 15px;
            font-family: 'Courier New', monospace;
            font-size: 0.95rem;
            line-height: 1.5;
        }
        
        .highlight {
            color: var(--accent);
            font-weight: 600;
        }
        
        .note {
            background: #2d2d2d;
            border-radius: 8px;
            padding: 15px;
            margin-top: 20px;
            border-left: 4px solid var(--success);
        }
        
        .note-title {
            font-weight: 600;
            color: var(--success);
            margin-bottom: 8px;
            display: flex;
            align-items: center;
            gap: 8px;
        }
        
        .export-options {
            display: flex;
            gap: 15px;
            margin-top: 20px;
            flex-wrap: wrap;
        }
        
        .export-btn {
            flex: 1;
            min-width: 150px;
        }
        
        .footer {
            text-align: center;
            margin-top: 40px;
            padding: 20px;
            color: var(--text-secondary);
            font-size: 0.9rem;
            border-top: 1px solid #2d2d2d;
        }
        
        .input-note {
            font-size: 0.85rem;
            color: var(--text-secondary);
            margin-top: 5px;
            font-style: italic;
        }
        
        .divider {
            height: 1px;
            background: linear-gradient(to right, transparent, #444, transparent);
            margin: 25px 0;
        }
        
        .info-box {
            background: var(--info-bg);
            border-radius: 10px;
            padding: 15px;
            margin-top: 20px;
            border-left: 4px solid var(--accent);
        }
        
        .info-title {
            font-weight: 600;
            margin-bottom: 8px;
            color: var(--accent);
            display: flex;
            align-items: center;
            gap: 8px;
        }
        
        .parameter-table {
            width: 100%;
            border-collapse: collapse;
            margin: 15px 0;
        }
        
        .parameter-table th {
            background-color: var(--table-header);
            padding: 12px 15px;
            text-align: left;
            border: 1px solid var(--table-border);
        }
        
        .parameter-table td {
            padding: 12px 15px;
            border: 1px solid var(--table-border);
            color: var(--text-light);
        }
        
        .parameter-table tr:nth-child(even) {
            background-color: var(--table-row);
        }
        
        .parameter-table tr:hover {
            background-color: #2d2d2d;
        }
        
        .parameter-section {
            background: #1e1e1e;
            border-radius: 10px;
            padding: 15px;
            margin-top: 20px;
        }
        
        .parameter-title {
            font-weight: 600;
            margin-bottom: 10px;
            color: var(--accent);
            display: flex;
            align-items: center;
            gap: 8px;
        }
        
        .antenna-config {
            display: flex;
            gap: 15px;
            margin-top: 10px;
        }
        
        .antenna-card {
            background: #252525;
            border-radius: 8px;
            padding: 15px;
            flex: 1;
            border: 1px solid #333;
        }
        
        .antenna-card.selected {
            border-color: var(--accent);
            box-shadow: 0 0 0 2px rgba(100, 0, 200, 0.3);
        }
        
        .antenna-card h3 {
            margin-bottom: 10px;
            color: var(--text-light);
            font-size: 1.1rem;
        }
        
        .antenna-card p {
            margin: 5px 0;
            font-size: 0.9rem;
        }
        
        .scenario-grid {
            display: grid;
            grid-template-columns: repeat(auto-fill, minmax(250px, 1fr));
            gap: 15px;
            margin-top: 15px;
        }
        
        .scenario-card {
            background: #252525;
            border-radius: 8px;
            padding: 15px;
            border: 1px solid #333;
            cursor: pointer;
            transition: all 0.2s;
        }
        
        .scenario-card:hover {
            border-color: var(--accent);
            transform: translateY(-3px);
        }
        
        .scenario-card.selected {
            border-color: var(--accent);
            box-shadow: 0 0 0 2px rgba(100, 0, 200, 0.3);
        }
        
        .scenario-card h3 {
            margin-bottom: 10px;
            color: var(--text-light);
            font-size: 1.1rem;
        }
        
        .scenario-card img {
            width: 100%;
            border-radius: 6px;
            margin-bottom: 10px;
            max-height: 120px;
            object-fit: cover;
        }
        
        .propagation-grid {
            display: grid;
            grid-template-columns: repeat(auto-fill, minmax(200px, 1fr));
            gap: 15px;
            margin-top: 15px;
        }
        
        .propagation-card {
            background: #252525;
            border-radius: 8px;
            padding: 15px;
            border: 1px solid #333;
            cursor: pointer;
            transition: all 0.2s;
        }
        
        .propagation-card:hover {
            border-color: var(--accent);
            transform: translateY(-3px);
        }
        
        .propagation-card.selected {
            border-color: var(--accent);
            box-shadow: 0 0 0 2px rgba(100, 0, 200, 0.3);
        }
        
        .propagation-card h3 {
            margin-bottom: 10px;
            color: var(--text-light);
            font-size: 1.1rem;
        }
        
        .propagation-card p {
            margin: 5px 0;
            font-size: 0.9rem;
        }
        
        .table-section {
            margin-top: 20px;
        }
        
        .table-title {
            font-weight: 600;
            margin-bottom: 10px;
            color: var(--accent);
            display: flex;
            align-items: center;
            gap: 8px;
        }
        
        .reference-table {
            width: 100%;
            border-collapse: collapse;
            margin: 10px 0;
        }
        
        .reference-table th {
            background-color: var(--table-header);
            padding: 10px 15px;
            text-align: left;
            border: 1px solid var(--table-border);
        }
        
        .reference-table td {
            padding: 10px 15px;
            border: 1px solid var(--table-border);
            color: var(--text-light);
        }
        
        .reference-table tr:nth-child(even) {
            background-color: var(--table-row);
        }
        
        .reference-table tr:hover {
            background-color: #2d2d2d;
        }
        
        .reference-table caption {
            font-weight: 600;
            color: var(--accent);
            text-align: left;
            padding: 10px 0;
            font-size: 1.1rem;
        }
        
        .reference-table th:first-child, .reference-table td:first-child {
            width: 20%;
        }
        
        .reference-table th:nth-child(2), .reference-table td:nth-child(2) {
            width: 15%;
        }
        
        .reference-table th:nth-child(3), .reference-table td:nth-child(3) {
            width: 20%;
        }
        
        .reference-table th:nth-child(4), .reference-table td:nth-child(4) {
            width: 20%;
        }
        
        .reference-table th:nth-child(5), .reference-table td:nth-child(5) {
            width: 25%;
        }
    </style>
</head>
<body>
    <div class="container">
        <header>
            <h1>5G Coverage Dimensioning Calculator</h1>
            <p class="subtitle">Calculate the number of base stations needed for 5G coverage based on your specific parameters. Enter your values and get instant results with export capabilities.</p>
        </header>
        
        <div class="app-container">
            <div class="card">
                <div class="card-header">
                    Input Parameters
                </div>
                <div class="card-body">
                    <div class="form-group">
                        <label for="total_area">Total Area (km²)</label>
                        <input type="number" id="total_area" value="10" min="0.1" step="0.1">
                        <div class="input-note">The area that needs to be covered by the network</div>
                    </div>
                    
                    <div class="form-group">
                        <label for="frequency">Frequency (GHz)</label>
                        <input type="number" id="frequency" value="3.5" min="0.1" step="0.1">
                        <div class="input-note">Operating frequency of the network (e.g., 3.5 GHz)</div>
                    </div>
                    
                    <div class="form-group">
                        <label for="bandwidth">Bandwidth (MHz)</label>
                        <input type="number" id="bandwidth" value="20" min="1" step="1">
                        <div class="input-note">Channel bandwidth (e.g., 20 MHz)</div>
                    </div>
                    
                    <div class="divider"></div>
                    
                    <div class="parameter-section">
                        <div class="parameter-title">
                            <i>📡</i> Antenna Configuration
                        </div>
                        <div class="antenna-config">
                            <div class="antenna-card selected" onclick="selectAntennaConfig('64T64R AAU')">
                                <h3>64T64R AAU</h3>
                                <p>gNB Max Power: 53 dBm</p>
                                <p>Ant Gain per TRx: 10 dB</p>
                                <p>BF Gain: 14 dB</p>
                                <p>Cable loss: 0 dB</p>
                            </div>
                            <div class="antenna-card" onclick="selectAntennaConfig('32T32R AAU')">
                                <h3>32T32R AAU</h3>
                                <p>gNB Max Power: 53 dBm</p>
                                <p>Ant Gain per TRx: 12 dB</p>
                                <p>BF Gain: 12 dB</p>
                                <p>Cable loss: 0 dB</p>
                            </div>
                            <div class="antenna-card" onclick="selectAntennaConfig('16T16R AAU')">
                                <h3>16T16R AAU</h3>
                                <p>gNB Max Power: 53 dBm</p>
                                <p>Ant Gain per TRx: 15 dB</p>
                                <p>BF Gain: 9 dB</p>
                                <p>Cable loss: 0 dB</p>
                            </div>
                        </div>
                        <div class="antenna-card" style="margin-top: 10px;" onclick="selectAntennaConfig('8T8R RRU')">
                            <h3>8T8R RRU</h3>
                            <p>gNB Max Power: 53.8 dBm</p>
                            <p>Ant Gain per TRx: 16 dB</p>
                            <p>BF Gain: 5 dB</p>
                            <p>Cable loss: 0.5 dB</p>
                        </div>
                        <input type="hidden" id="antenna_config" value="64T64R AAU">
                    </div>
                    
                    <div class="parameter-section">
                        <div class="parameter-title">
                            <i>🌳</i> Propagation Environment
                        </div>
                        <div class="propagation-grid">
                            <div class="propagation-card selected" onclick="selectPropagation('Dense urban')">
                                <h3>Dense urban</h3>
                                <p>Propagation Loss: 26 dB (3.5 GHz)</p>
                            </div>
                            <div class="propagation-card" onclick="selectPropagation('Urban')">
                                <h3>Urban</h3>
                                <p>Propagation Loss: 22 dB (3.5 GHz)</p>
                            </div>
                            <div class="propagation-card" onclick="selectPropagation('Suburban')">
                                <h3>Suburban</h3>
                                <p>Propagation Loss: 18 dB (3.5 GHz)</p>
                            </div>
                            <div class="propagation-card" onclick="selectPropagation('Rural')">
                                <h3>Rural</h3>
                                <p>Propagation Loss: 15 dB (3.5 GHz)</p>
                            </div>
                        </div>
                        <input type="hidden" id="propagation_env" value="Dense urban">
                    </div>
                    
                    <div class="parameter-section">
                        <div class="parameter-title">
                            <i>🌳</i> Scenario Selection
                        </div>
                        <div class="scenario-grid">
                            <div class="scenario-card selected" onclick="selectScenario('one sparse tree')">
                                <h3>One sparse tree</h3>
                                <img src="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='200' height='100' viewBox='0 0 200 100'%3E%3Crect width='200' height='100' fill='%23121212'/%3E%3Ccircle cx='100' cy='50' r='20' fill='%234CAF50'/%3E%3Crect x='50' y='70' width='100' height='30' fill='%23795548'/%3E%3Cpath d='M40,70 L60,50 L80,70' stroke='%234CAF50' stroke-width='2' fill='none'/%3E%3Cpath d='M120,70 L140,50 L160,70' stroke='%234CAF50' stroke-width='2' fill='none'/%3E%3C/svg%3E" alt="One sparse tree">
                                <p>Typical Value: 5 dB</p>
                            </div>
                            <div class="scenario-card" onclick="selectScenario('one dense trees')">
                                <h3>One dense trees</h3>
                                <img src="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='200' height='100' viewBox='0 0 200 100'%3E%3Crect width='200' height='100' fill='%23121212'/%3E%3Ccircle cx='70' cy='40' r='15' fill='%234CAF50'/%3E%3Ccircle cx='100' cy='50' r='15' fill='%234CAF50'/%3E%3Ccircle cx='130' cy='40' r='15' fill='%234CAF50'/%3E%3Crect x='50' y='70' width='100' height='30' fill='%23795548'/%3E%3C/svg%3E" alt="One dense trees">
                                <p>Typical Value: 11 dB (partly) / 16 dB (dense)</p>
                            </div>
                            <div class="scenario-card" onclick="selectScenario('double trees')">
                                <h3>Double trees</h3>
                                <img src="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='200' height='100' viewBox='0 0 200 100'%3E%3Crect width='200' height='100' fill='%23121212'/%3E%3Ccircle cx='50' cy='40' r='15' fill='%234CAF50'/%3E%3Ccircle cx='100' cy='50' r='15' fill='%234CAF50'/%3E%3Ccircle cx='150' cy='40' r='15' fill='%234CAF50'/%3E%3Crect x='50' y='70' width='100' height='30' fill='%23795548'/%3E%3C/svg%3E" alt="Double trees">
                                <p>Typical Value: 19 dB</p>
                            </div>
                            <div class="scenario-card" onclick="selectScenario('triple trees')">
                                <h3>Triple trees</h3>
                                <img src="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='200' height='100' viewBox='0 0 200 100'%3E%3Crect width='200' height='100' fill='%23121212'/%3E%3Ccircle cx='40' cy='40' r='15' fill='%234CAF50'/%3E%3Ccircle cx='80' cy='50' r='15' fill='%234CAF50'/%3E%3Ccircle cx='120' cy='40' r='15' fill='%234CAF50'/%3E%3Ccircle cx='160' cy='50' r='15' fill='%234CAF50'/%3E%3Crect x='50' y='70' width='100' height='30' fill='%23795548'/%3E%3C/svg%3E" alt="Triple trees">
                                <p>Typical Value: 24 dB</p>
                            </div>
                        </div>
                        <input type="hidden" id="scenario" value="one sparse tree">
                    </div>
                    
                    <div class="form-group">
                        <label for="fading_margin">Shadow Fading Margin (dB)</label>
                        <input type="number" id="fading_margin" value="6" step="0.1">
                        <div class="input-note">Based on the selected scenario and LOS/NLOS conditions</div>
                    </div>
                    
                    <div class="form-group">
                        <label for="foliage_loss">Foliage Loss (dB)</label>
                        <input type="number" id="foliage_loss" value="11" step="0.1" readonly>
                        <div class="input-note">Value based on frequency and tree density (3.5 GHz, 2 trees)</div>
                    </div>
                    
                    <div class="form-group">
                        <label for="body_loss">Body Loss (dB)</label>
                        <input type="number" id="body_loss" value="3" step="0.1" readonly>
                        <div class="input-note">Value based on frequency (3.5 GHz)</div>
                    </div>
                    
                    <div class="form-group">
                        <label for="interference_margin_dl">Interference Margin DL (dB)</label>
                        <input type="number" id="interference_margin_dl" value="6" step="0.1" readonly>
                        <div class="input-note">Value based on frequency (3.5 GHz)</div>
                    </div>
                    
                    <div class="form-group">
                        <label for="interference_margin_ul">Interference Margin UL (dB)</label>
                        <input type="number" id="interference_margin_ul" value="2" step="0.1" readonly>
                        <div class="input-note">Value based on frequency (3.5 GHz)</div>
                    </div>
                    
                    <div class="form-group">
                        <label for="rain_ice_margin">Rain/Ice Margin (dB)</label>
                        <input type="number" id="rain_ice_margin" value="0" step="0.1" readonly>
                        <div class="input-note">Value based on frequency (3.5 GHz)</div>
                    </div>
                    
                    <div class="form-group">
                        <label>User Equipment (UE) Parameters</label>
                        <div class="input-grid">
                            <div>
                                <label for="UE_power">UE Max Power (dBm)</label>
                                <input type="number" id="UE_power" value="23" step="0.1">
                            </div>
                            <div>
                                <label for="UE_gain">UE Antenna Gain (dB)</label>
                                <input type="number" id="UE_gain" value="0" step="0.1">
                            </div>
                        </div>
                    </div>
                    
                    <div class="form-group">
                        <label>Noise Figure & SINR Requirements</label>
                        <div class="input-grid">
                            <div>
                                <label for="NF_UE">NF"UE" (dB)</label>
                                <input type="number" id="NF_UE" value="9" step="0.1">
                            </div>
                            <div>
                                <label for="NF_eNB">NF"eNB" (dB)</label>
                                <input type="number" id="NF_eNB" value="5" step="0.1">
                            </div>
                        </div>
                        <div class="input-grid" style="margin-top: 15px;">
                            <div>
                                <label for="SINR_DL">Required SINR for DL (dB)</label>
                                <input type="number" id="SINR_DL" value="14" step="0.1">
                            </div>
                            <div>
                                <label for="SINR_UL">Required SINR for UL (dB)</label>
                                <input type="number" id="SINR_UL" value="6" step="0.1">
                            </div>
                        </div>
                    </div>
                    
                    <div class="form-group">
                        <label>Additional Loss Parameters (dB)</label>
                        <div class="input-grid">
                            <div>
                                <label for="penetration_loss">Penetration Loss</label>
                                <input type="number" id="penetration_loss" value="0" step="0.1">
                            </div>
                            <div>
                                <label for="cable_loss">Cable Loss</label>
                                <input type="number" id="cable_loss" value="0" step="0.1" readonly>
                            </div>
                        </div>
                    </div>
                    
                    <div class="btn-container">
                        <button class="btn" onclick="calculateCoverage()">
                            <i>📊</i> Calculate Coverage
                        </button>
                    </div>
                    
                    <div class="export-options">
                        <button class="btn btn-export export-btn" onclick="exportToExcel()">
                            <i>📈</i> Export to Excel
                        </button>
                        <button class="btn btn-export export-btn" onclick="exportToPDF()">
                            <i>📄</i> Export to PDF
                        </button>
                        <button class="btn btn-export export-btn" onclick="exportToImage()">
                            <i>🖼️</i> Export as Image
                        </button>
                    </div>
                </div>
            </div>
            
            <div class="card">
                <div class="card-header">
                    Calculation Results
                </div>
                <div class="card-body">
                    <div class="results-grid">
                        <div class="result-card">
                            <div class="result-title">DL Rx Sensitivity</div>
                            <div class="result-value" id="rx_sens_dl">-77.99 dBm</div>
                        </div>
                        <div class="result-card">
                            <div class="result-title">UL Rx Sensitivity</div>
                            <div class="result-value" id="rx_sens_ul">-89.99 dBm</div>
                        </div>
                        <div class="result-card">
                            <div class="result-title">DL MAPL</div>
                            <div class="result-value" id="mapl_dl">102.99 dB</div>
                        </div>
                        <div class="result-card">
                            <div class="result-title">UL MAPL</div>
                            <div class="result-value" id="mapl_ul">102.40 dB</div>
                        </div>
                        <div class="result-card">
                            <div class="result-title">DL Distance (d3d)</div>
                            <div class="result-value" id="d3d_dl">820.0 m</div>
                        </div>
                        <div class="result-card">
                            <div class="result-title">UL Distance (d3d)</div>
                            <div class="result-value" id="d3d_ul">771.0 m</div>
                        </div>
                        <div class="result-card">
                            <div class="result-title">DL Site Area</div>
                            <div class="result-value" id="site_area_dl">1.34 km²</div>
                        </div>
                        <div class="result-card">
                            <div class="result-title">UL Site Area</div>
                            <div class="result-value" id="site_area_ul">1.19 km²</div>
                        </div>
                    </div>
                    
                    <div class="result-card" style="grid-column: 1 / -1; margin-top: 20px;">
                        <div class="result-title" style="font-size: 1.4rem; color: var(--success);">
                            Required Number of Sites
                        </div>
                        <div class="result-value bold" id="total_sites">8 sites</div>
                    </div>
                    
                    <div class="calculation-steps">
                        <div class="step-title">
                            <i>🔍</i> Calculation Steps
                        </div>
                        <div class="step-content" id="calculation_steps">
                            <p><span class="highlight">For DL:</span></p>
                            <p>1. Rx Sensitivity = [-174 + 10log(20,000,000)] + 9 + 14 = -77.99 dBm</p>
                            <p>2. MAPL = 49 - 0 + 24 - 3 - 22 - 6 - 0 - 11 - 6 - (-77.99) = 102.99 dB</p>
                            <p>3. d<sub>3d</sub> = 10<sup>(102.99 - 28.0 - 20log(3.5)) / 22.0</sup> = 820.0 m</p>
                            <p>4. Site Area = 2 × (0.82)<sup>2</sup> = 1.34 km²</p>
                            <p>5. Sites Required = ceil(10 / 1.34) = 8 sites</p>
                            <p><br/><span class="highlight">For UL:</span></p>
                            <p>1. Rx Sensitivity = [-174 + 10log(20,000,000)] + 5 + 6 = -89.99 dBm</p>
                            <p>2. MAPL = 23 - 0 + 24 - 3 - 22 - 6 - 0 - 11 - 2 - (-89.99) = 102.40 dB</p>
                            <p>3. d<sub>3d</sub> = 10<sup>(102.40 - 28.0 - 20log(3.5)) / 22.0</sup> = 771.0 m</p>
                            <p>4. Site Area = 2 × (0.771)<sup>2</sup> = 1.19 km²</p>
                            <p>5. Sites Required = ceil(10 / 1.19) = 9 sites</p>
                            <p><br/><span class="highlight">Final Result:</span> Maximum of DL and UL requirements = 9 sites</p>
                        </div>
                    </div>
                    
                    <div class="info-box">
                        <div class="info-title">Link Budget Parameters</div>
                        <table class="parameter-table">
                            <thead>
                                <tr>
                                    <th>Parameter</th>
                                    <th>Value</th>
                                    <th>Source</th>
                                </tr>
                            </thead>
                            <tbody>
                                <tr>
                                    <td>gNodeB Transmit Power</td>
                                    <td id="gNB_power">53 dBm</td>
                                    <td>Antenna Configuration</td>
                                </tr>
                                <tr>
                                    <td>gNodeB Antenna Gain</td>
                                    <td id="gNB_gain">10 dB</td>
                                    <td>Antenna Configuration</td>
                                </tr>
                                <tr>
                                    <td>gNodeB Cable Loss</td>
                                    <td id="cable_loss_value">0 dB</td>
                                    <td>Antenna Configuration</td>
                                </tr>
                                <tr>
                                    <td>Penetration Loss</td>
                                    <td id="penetration_loss_value">0 dB</td>
                                    <td>User Input</td>
                                </tr>
                                <tr>
                                    <td>Foliage Loss</td>
                                    <td id="foliage_loss_value">11 dB</td>
                                    <td>Frequency & Scenario</td>
                                </tr>
                                <tr>
                                    <td>Body Loss</td>
                                    <td id="body_loss_value">3 dB</td>
                                    <td>Frequency</td>
                                </tr>
                                <tr>
                                    <td>Interference Margin DL</td>
                                    <td id="interference_margin_dl_value">6 dB</td>
                                    <td>Frequency</td>
                                </tr>
                                <tr>
                                    <td>Interference Margin UL</td>
                                    <td id="interference_margin_ul_value">2 dB</td>
                                    <td>Frequency</td>
                                </tr>
                                <tr>
                                    <td>Shadow Fading Margin</td>
                                    <td id="fading_margin_value">6 dB</td>
                                    <td>Scenario</td>
                                </tr>
                                <tr>
                                    <td>Rain/Ice Margin</td>
                                    <td id="rain_ice_margin_value">0 dB</td>
                                    <td>Frequency</td>
                                </tr>
                                <tr>
                                    <td>UE Antenna Gain</td>
                                    <td id="UE_gain_value">0 dB</td>
                                    <td>User Input</td>
                                </tr>
                                <tr>
                                    <td>Thermal Noise Power</td>
                                    <td>-174 dBm</td>
                                    <td>Constant</td>
                                </tr>
                                <tr>
                                    <td>UE Noise Figure</td>
                                    <td id="NF_UE_value">9 dB</td>
                                    <td>User Input</td>
                                </tr>
                                <tr>
                                    <td>Demodulation Threshold SINR DL</td>
                                    <td id="SINR_DL_value">14 dB</td>
                                    <td>User Input</td>
                                </tr>
                                <tr>
                                    <td>Demodulation Threshold SINR UL</td>
                                    <td id="SINR_UL_value">6 dB</td>
                                    <td>User Input</td>
                                </tr>
                            </tbody>
                        </table>
                    </div>
                    
                    <div class="table-section">
                        <div class="table-title">
                            <i>📋</i> Reference Tables
                        </div>
                        
                        <div class="info-box">
                            <div class="info-title">Typical Foliage Loss</div>
                            <table class="reference-table">
                                <caption>Typical Foliage Loss (dB)</caption>
                                <thead>
                                    <tr>
                                        <th>Frequency Band (GHz)</th>
                                        <th>Sparse tree</th>
                                        <th>Dense tree</th>
                                        <th>2 tree</th>
                                        <th>3 tree</th>
                                    </tr>
                                </thead>
                                <tbody>
                                    <tr>
                                        <td>3.5</td>
                                        <td>8</td>
                                        <td>15</td>
                                        <td>19</td>
                                        <td>24</td>
                                    </tr>
                                    <tr>
                                        <td>7.5</td>
                                        <td>11</td>
                                        <td>19</td>
                                        <td>24</td>
                                        <td>28</td>
                                    </tr>
                                    <tr>
                                        <td>8.5</td>
                                        <td>11</td>
                                        <td>19</td>
                                        <td>24</td>
                                        <td>28</td>
                                    </tr>
                                </tbody>
                            </table>
                        </div>
                        
                        <div class="info-box">
                            <div class="info-title">Typical Body Loss</div>
                            <table class="reference-table">
                                <caption>Typical Body Loss (dB)</caption>
                                <thead>
                                    <tr>
                                        <th>Frequency Band (GHz)</th>
                                        <th>Body loss</th>
                                    </tr>
                                </thead>
                                <tbody>
                                    <tr>
                                        <td>3-5</td>
                                        <td>8-40</td>
                                    </tr>
                                    <tr>
                                        <td>3</td>
                                        <td>15</td>
                                    </tr>
                                </tbody>
                            </table>
                        </div>
                        
                        <div class="info-box">
                            <div class="info-title">Interference Margin</div>
                            <table class="reference-table">
                                <caption>Interference Margin (dB)</caption>
                                <thead>
                                    <tr>
                                        <th>Frequency Band (GHz)</th>
                                        <th>Typical interference margin DL</th>
                                        <th>Typical interference margin UL</th>
                                    </tr>
                                </thead>
                                <tbody>
                                    <tr>
                                        <td>3.5</td>
                                        <td>6</td>
                                        <td>2</td>
                                    </tr>
                                    <tr>
                                        <td>28</td>
                                        <td>1</td>
                                        <td>0.5</td>
                                    </tr>
                                </tbody>
                            </table>
                        </div>
                        
                        <div class="info-box">
                            <div class="info-title">MCS Index Table</div>
                            <table class="reference-table">
                                <caption>MCS Index to Modulation and Coding Rate</caption>
                                <thead>
                                    <tr>
                                        <th>SINR [dB]</th>
                                        <th>CQI code</th>
                                        <th>Modulation</th>
                                        <th>Code Rate</th>
                                        <th>Spectral efficiency</th>
                                    </tr>
                                </thead>
                                <tbody>
                                    <tr>
                                        <td>-6.7</td>
                                        <td>1</td>
                                        <td>QPSK</td>
                                        <td>0.076</td>
                                        <td>0.15</td>
                                    </tr>
                                    <tr>
                                        <td>-4.7</td>
                                        <td>2</td>
                                        <td>QPSK</td>
                                        <td>0.12</td>
                                        <td>0.23</td>
                                    </tr>
                                    <tr>
                                        <td>-2.3</td>
                                        <td>3</td>
                                        <td>QPSK</td>
                                        <td>0.19</td>
                                        <td>0.38</td>
                                    </tr>
                                    <tr>
                                        <td>0.2</td>
                                        <td>4</td>
                                        <td>QPSK</td>
                                        <td>0.3</td>
                                        <td>0.60</td>
                                    </tr>
                                    <tr>
                                        <td>2.4</td>
                                        <td>5</td>
                                        <td>QPSK</td>
                                        <td>0.44</td>
                                        <td>0.88</td>
                                    </tr>
                                    <tr>
                                        <td>4.3</td>
                                        <td>6</td>
                                        <td>QPSK</td>
                                        <td>0.59</td>
                                        <td>1.18</td>
                                    </tr>
                                    <tr>
                                        <td>5.9</td>
                                        <td>7</td>
                                        <td>16QAM</td>
                                        <td>0.37</td>
                                        <td>1.48</td>
                                    </tr>
                                    <tr>
                                        <td>8.1</td>
                                        <td>8</td>
                                        <td>16QAM</td>
                                        <td>0.48</td>
                                        <td>1.91</td>
                                    </tr>
                                    <tr>
                                        <td>10.3</td>
                                        <td>9</td>
                                        <td>16QAM</td>
                                        <td>0.6</td>
                                        <td>2.41</td>
                                    </tr>
                                    <tr>
                                        <td>11.7</td>
                                        <td>10</td>
                                        <td>64QAM</td>
                                        <td>0.45</td>
                                        <td>2.73</td>
                                    </tr>
                                    <tr>
                                        <td>14.1</td>
                                        <td>11</td>
                                        <td>64QAM</td>
                                        <td>0.55</td>
                                        <td>3.32</td>
                                    </tr>
                                    <tr>
                                        <td>16.3</td>
                                        <td>12</td>
                                        <td>64QAM</td>
                                        <td>0.65</td>
                                        <td>3.90</td>
                                    </tr>
                                    <tr>
                                        <td>18.7</td>
                                        <td>13</td>
                                        <td>64QAM</td>
                                        <td>0.75</td>
                                        <td>4.52</td>
                                    </tr>
                                    <tr>
                                        <td>21.0</td>
                                        <td>14</td>
                                        <td>64QAM</td>
                                        <td>0.85</td>
                                        <td>5.12</td>
                                    </tr>
                                    <tr>
                                        <td>22.7</td>
                                        <td>15</td>
                                        <td>64QAM</td>
                                        <td>0.93</td>
                                        <td>5.55</td>
                                    </tr>
                                </tbody>
                            </table>
                        </div>
                    </div>
                </div>
            </div>
        </div>
        
        <div class="footer">
            <p>5G Coverage Dimensioning Calculator | Based on 3GPP standards and industry best practices</p>
            <p>Generated on: Tuesday, February 10, 2026</p>
            <p> Designed by Eng. Said Ragab Baz   Developed by Eng. Ahmed Karam Ali  </p>
        </div>
    </div>

    <script>
        // Initialize with default values
        document.addEventListener('DOMContentLoaded', function() {
            // Set initial values based on tables
            setFoliageLoss();
            setBodyLoss();
            setInterferenceMargin();
            setRainIceMargin();
            calculateCoverage();
        });
        
        function selectAntennaConfig(config) {
            // Update all antenna cards
            const cards = document.querySelectorAll('.antenna-card');
            cards.forEach(card => {
                card.classList.remove('selected');
            });
            
            // Find the clicked card and mark it as selected
            const selectedCard = Array.from(cards).find(card => 
                card.querySelector('h3').textContent === config);
            if (selectedCard) {
                selectedCard.classList.add('selected');
            }
            
            // Update hidden input
            document.getElementById('antenna_config').value = config;
            
            // Update antenna configuration display
            document.getElementById('selected_config').textContent = config;
            
            // Update antenna parameters based on selection
            switch(config) {
                case '64T64R AAU':
                    document.getElementById('gNB_power').textContent = '53 dBm';
                    document.getElementById('gNB_gain').textContent = '10 dB';
                    document.getElementById('bf_gain').textContent = '14 dB';
                    document.getElementById('cable_loss').textContent = '0 dB';
                    document.getElementById('cable_loss_value').textContent = '0 dB';
                    document.getElementById('cable_loss').value = '0';
                    break;
                case '32T32R AAU':
                    document.getElementById('gNB_power').textContent = '53 dBm';
                    document.getElementById('gNB_gain').textContent = '12 dB';
                    document.getElementById('bf_gain').textContent = '12 dB';
                    document.getElementById('cable_loss').textContent = '0 dB';
                    document.getElementById('cable_loss_value').textContent = '0 dB';
                    document.getElementById('cable_loss').value = '0';
                    break;
                case '16T16R AAU':
                    document.getElementById('gNB_power').textContent = '53 dBm';
                    document.getElementById('gNB_gain').textContent = '15 dB';
                    document.getElementById('bf_gain').textContent = '9 dB';
                    document.getElementById('cable_loss').textContent = '0 dB';
                    document.getElementById('cable_loss_value').textContent = '0 dB';
                    document.getElementById('cable_loss').value = '0';
                    break;
                case '8T8R RRU':
                    document.getElementById('gNB_power').textContent = '53.8 dBm';
                    document.getElementById('gNB_gain').textContent = '16 dB';
                    document.getElementById('bf_gain').textContent = '5 dB';
                    document.getElementById('cable_loss').textContent = '0.5 dB';
                    document.getElementById('cable_loss_value').textContent = '0.5 dB';
                    document.getElementById('cable_loss').value = '0.5';
                    break;
                default:
                    document.getElementById('gNB_power').textContent = '53 dBm';
                    document.getElementById('gNB_gain').textContent = '10 dB';
                    document.getElementById('bf_gain').textContent = '14 dB';
                    document.getElementById('cable_loss').textContent = '0 dB';
                    document.getElementById('cable_loss_value').textContent = '0 dB';
                    document.getElementById('cable_loss').value = '0';
            }
            
            // Recalculate coverage
            calculateCoverage();
        }
        
        function selectPropagation(env) {
            // Update all propagation cards
            const cards = document.querySelectorAll('.propagation-card');
            cards.forEach(card => {
                card.classList.remove('selected');
            });
            
            // Find the clicked card and mark it as selected
            const selectedCard = Array.from(cards).find(card => 
                card.querySelector('h3').textContent === env);
            if (selectedCard) {
                selectedCard.classList.add('selected');
            }
            
            // Update hidden input
            document.getElementById('propagation_env').value = env;
            
            // Update propagation environment display
            document.getElementById('selected_env').textContent = env;
            
            // Update propagation loss based on selection
            const freq = parseFloat(document.getElementById('frequency').value) || 3.5;
            let loss = 0;
            
            // Simple mapping for demonstration
            switch(env) {
                case 'Dense urban':
                    loss = 26;
                    break;
                case 'Urban':
                    loss = 22;
                    break;
                case 'Suburban':
                    loss = 18;
                    break;
                case 'Rural':
                    loss = 15;
                    break;
                default:
                    loss = 26;
            }
            
            document.getElementById('propagation_loss').textContent = `${loss} dB`;
            
            // Recalculate coverage
            calculateCoverage();
        }
        
        function selectScenario(scenario) {
            // Update all scenario cards
            const cards = document.querySelectorAll('.scenario-card');
            cards.forEach(card => {
                card.classList.remove('selected');
            });
            
            // Find the clicked card and mark it as selected
            const selectedCard = Array.from(cards).find(card => 
                card.querySelector('h3').textContent === scenario);
            if (selectedCard) {
                selectedCard.classList.add('selected');
            }
            
            // Update hidden input
            document.getElementById('scenario').value = scenario;
            
            // Update scenario display
            document.getElementById('selected_scenario').textContent = scenario;
            
            // Set scenario loss based on selection
            let loss = 5;
            switch(scenario) {
                case 'one sparse tree':
                    loss = 5;
                    break;
                case 'one dense trees':
                    loss = 16; // Using the dense value
                    break;
                case 'double trees':
                    loss = 19;
                    break;
                case 'triple trees':
                    loss = 24;
                    break;
                default:
                    loss = 5;
            }
            
            document.getElementById('scenario_loss_value').textContent = `${loss} dB`;
            document.getElementById('scenario_loss').value = loss;
            
            // Update fading margin based on scenario
            document.getElementById('fading_margin').value = loss;
            document.getElementById('fading_margin_value').textContent = `${loss} dB`;
            
            // Set foliage loss based on scenario
            setFoliageLoss();
            setBodyLoss();
            setInterferenceMargin();
            setRainIceMargin();
            
            // Recalculate coverage
            calculateCoverage();
        }
        
        function setFoliageLoss() {
            const freq = parseFloat(document.getElementById('frequency').value) || 3.5;
            const scenario = document.getElementById('scenario').value;
            
            let loss = 0;
            switch(scenario) {
                case 'one sparse tree':
                    loss = 8;
                    break;
                case 'one dense trees':
                    loss = 15;
                    break;
                case 'double trees':
                    loss = 19;
                    break;
                case 'triple trees':
                    loss = 24;
                    break;
                default:
                    loss = 11;
            }
            
            document.getElementById('foliage_loss').value = loss;
            document.getElementById('foliage_loss_value').textContent = `${loss} dB`;
        }
        
        function setBodyLoss() {
            const freq = parseFloat(document.getElementById('frequency').value) || 3.5;
            
            // For simplicity, using a fixed value for 3.5 GHz
            let loss = 3;
            
            document.getElementById('body_loss').value = loss;
            document.getElementById('body_loss_value').textContent = `${loss} dB`;
        }
        
        function setInterferenceMargin() {
            const freq = parseFloat(document.getElementById('frequency').value) || 3.5;
            
            // For simplicity, using values from the table for 3.5 GHz
            let dlMargin = 6;
            let ulMargin = 2;
            
            document.getElementById('interference_margin_dl').value = dlMargin;
            document.getElementById('interference_margin_dl_value').textContent = `${dlMargin} dB`;
            document.getElementById('interference_margin_ul').value = ulMargin;
            document.getElementById('interference_margin_ul_value').textContent = `${ulMargin} dB`;
        }
        
        function setRainIceMargin() {
            const freq = parseFloat(document.getElementById('frequency').value) || 3.5;
            
            // For simplicity, using values from the table for 3.5 GHz
            let margin = 0;
            
            document.getElementById('rain_ice_margin').value = margin;
            document.getElementById('rain_ice_margin_value').textContent = `${margin} dB`;
        }
        
        function calculateCoverage() {
            // Get input values
            const totalArea = parseFloat(document.getElementById('total_area').value) || 10;
            const freq = parseFloat(document.getElementById('frequency').value) || 3.5;
            const bandwidth = parseFloat(document.getElementById('bandwidth').value) * 1e6; // Convert MHz to Hz
            const UEPower = parseFloat(document.getElementById('UE_power').value) || 23;
            const UEGain = parseFloat(document.getElementById('UE_gain').value) || 0;
            const NF_UE = parseFloat(document.getElementById('NF_UE').value) || 9;
            const NF_eNB = parseFloat(document.getElementById('NF_eNB').value) || 5;
            const SINR_DL = parseFloat(document.getElementById('SINR_DL').value) || 14;
            const SINR_UL = parseFloat(document.getElementById('SINR_UL').value) || 6;
            const bodyLoss = parseFloat(document.getElementById('body_loss').value) || 3;
            const shadowFading = parseFloat(document.getElementById('fading_margin').value) || 6;
            const rainFading = parseFloat(document.getElementById('rain_ice_margin').value) || 0;
            const IM_DL = parseFloat(document.getElementById('interference_margin_dl').value) || 6;
            const IM_UL = parseFloat(document.getElementById('interference_margin_ul').value) || 2;
            const foliageLoss = parseFloat(document.getElementById('foliage_loss').value) || 11;
            const penetrationLoss = parseFloat(document.getElementById('penetration_loss').value) || 0;
            const cableLoss = parseFloat(document.getElementById('cable_loss').value) || 0;
            
            // Get antenna configuration values
            const antennaConfig = document.getElementById('antenna_config').value;
            let eNBPower, gNBGain;
            
            switch(antennaConfig) {
                case '64T64R AAU':
                    eNBPower = 53;
                    gNBGain = 10;
                    break;
                case '32T32R AAU':
                    eNBPower = 53;
                    gNBGain = 12;
                    break;
                case '16T16R AAU':
                    eNBPower = 53;
                    gNBGain = 15;
                    break;
                case '8T8R RRU':
                    eNBPower = 53.8;
                    gNBGain = 16;
                    break;
                default:
                    eNBPower = 53;
                    gNBGain = 10;
            }
            
            // Calculate Rx Sensitivity
            function calculateRxSensitivity(bw, nf, sinr) {
                return -174 + 10 * Math.log10(bw) + nf + sinr;
            }
            
            const RxSens_DL = calculateRxSensitivity(bandwidth, NF_UE, SINR_DL);
            const RxSens_UL = calculateRxSensitivity(bandwidth, NF_eNB, SINR_UL);
            
            // Calculate total losses
            const totalLosses_DL = bodyLoss + shadowFading + rainFading + IM_DL + foliageLoss + penetrationLoss + cableLoss;
            const totalLosses_UL = bodyLoss + shadowFading + rainFading + IM_UL + foliageLoss + penetrationLoss + cableLoss;
            
            // Calculate MAPL
            const MAPL_DL = eNBPower + gNBGain + UEGain - totalLosses_DL - RxSens_DL;
            const MAPL_UL = UEPower + UEGain + gNBGain - totalLosses_UL - RxSens_UL;
            
            // Calculate d3d using Umi-model
            function calculateD3d(mapl, f) {
                return Math.pow(10, (mapl - 28.0 - 20 * Math.log10(f)) / 22.0);
            }
            
            const d3d_DL = calculateD3d(MAPL_DL, freq);
            const d3d_UL = calculateD3d(MAPL_UL, freq);
            
            // Calculate site area
            const siteArea_DL = 2 * Math.pow(d3d_DL / 1000, 2);
            const siteArea_UL = 2 * Math.pow(d3d_UL / 1000, 2);
            
            // Calculate number of sites
            const sites_DL = Math.ceil(totalArea / siteArea_DL);
            const sites_UL = Math.ceil(totalArea / siteArea_UL);
            const totalSites = Math.max(sites_DL, sites_UL);
            
            // Update results
            document.getElementById('rx_sens_dl').textContent = RxSens_DL.toFixed(2) + ' dBm';
            document.getElementById('rx_sens_ul').textContent = RxSens_UL.toFixed(2) + ' dBm';
            document.getElementById('mapl_dl').textContent = MAPL_DL.toFixed(2) + ' dB';
            document.getElementById('mapl_ul').textContent = MAPL_UL.toFixed(2) + ' dB';
            document.getElementById('d3d_dl').textContent = d3d_DL.toFixed(1) + ' m';
            document.getElementById('d3d_ul').textContent = d3d_UL.toFixed(1) + ' m';
            document.getElementById('site_area_dl').textContent = siteArea_DL.toFixed(2) + ' km²';
            document.getElementById('site_area_ul').textContent = siteArea_UL.toFixed(2) + ' km²';
            document.getElementById('total_sites').textContent = totalSites + ' sites';
            
            // Update calculation steps
            const stepsHTML = `
                <p><span class="highlight">Link Budget Formula:</span></p>
                <p>Path loss (dB) = gNodeB transmit power (dBm) + gNodeB antenna gain (dBi) - gNodeB cable loss (dB) - penetration loss (dB) - foliage loss (dB) - body block loss (dB) - interference margin (dB) - rain/ice margin (dB) - slow fading margin (dB) + UE antenna gain (dB) - Thermal noise power (dBm) - UE noise figure (dB) - demodulation threshold SINR (dB)</p>
                <p><br/><span class="highlight">For DL:</span></p>
                <p>1. Rx Sensitivity = [-174 + 10log(${bandwidth.toLocaleString()})] + ${NF_UE} + ${SINR_DL} = ${RxSens_DL.toFixed(2)} dBm</p>
                <p>2. MAPL = ${eNBPower} - ${UEGain} + ${gNBGain} - ${bodyLoss} - ${shadowFading} - ${rainFading} - ${IM_DL} - ${foliageLoss} - ${penetrationLoss} - ${cableLoss} - (${RxSens_DL.toFixed(2)}) = ${MAPL_DL.toFixed(2)} dB</p>
                <p>3. d<sub>3d</sub> = 10<sup>(${MAPL_DL.toFixed(2)} - 28.0 - 20log(${freq})) / 22.0</sup> = ${d3d_DL.toFixed(1)} m</p>
                <p>4. Site Area = 2 × (${(d3d_DL/1000).toFixed(3)})<sup>2</sup> = ${siteArea_DL.toFixed(2)} km²</p>
                <p>5. Sites Required = ceil(${totalArea} / ${siteArea_DL.toFixed(2)}) = ${sites_DL} sites</p>
                <p><br/><span class="highlight">For UL:</span></p>
                <p>1. Rx Sensitivity = [-174 + 10log(${bandwidth.toLocaleString()})] + ${NF_eNB} + ${SINR_UL} = ${RxSens_UL.toFixed(2)} dBm</p>
                <p>2. MAPL = ${UEPower} - ${UEGain} + ${gNBGain} - ${bodyLoss} - ${shadowFading} - ${rainFading} - ${IM_UL} - ${foliageLoss} - ${penetrationLoss} - ${cableLoss} - (${RxSens_UL.toFixed(2)}) = ${MAPL_UL.toFixed(2)} dB</p>
                <p>3. d<sub>3d</sub> = 10<sup>(${MAPL_UL.toFixed(2)} - 28.0 - 20log(${freq})) / 22.0</sup> = ${d3d_UL.toFixed(1)} m</p>
                <p>4. Site Area = 2 × (${(d3d_UL/1000).toFixed(3)})<sup>2</sup> = ${siteArea_UL.toFixed(2)} km²</p>
                <p>5. Sites Required = ceil(${totalArea} / ${siteArea_UL.toFixed(2)}) = ${sites_UL} sites</p>
                <p><br/><span class="highlight">Final Result:</span> Maximum of DL and UL requirements = ${totalSites} sites</p>
            `;
            document.getElementById('calculation_steps').innerHTML = stepsHTML;
        }
        
        function exportToExcel() {
            const wb = XLSX.utils.book_new();
            
            // Create data for the report
            const reportData = [
                ["5G Coverage Dimensioning Report", "", "", ""],
                ["Generated on: " + new Date().toLocaleString(), "", "", ""],
                ["", "", "", ""],
                ["Input Parameters", "", "", ""],
                ["Total Area (km²)", document.getElementById('total_area').value, "", ""],
                ["Frequency (GHz)", document.getElementById('frequency').value, "", ""],
                ["Bandwidth (MHz)", document.getElementById('bandwidth').value, "", ""],
                ["Antenna Configuration", document.getElementById('antenna_config').value, "", ""],
                ["Propagation Environment", document.getElementById('propagation_env').value, "", ""],
                ["Scenario", document.getElementById('scenario').value, "", ""],
                ["UE Max Power (dBm)", document.getElementById('UE_power').value, "", ""],
                ["UE Antenna Gain (dB)", document.getElementById('UE_gain').value, "", ""],
                ["NF\"UE\" (dB)", document.getElementById('NF_UE').value, "", ""],
                ["NF\"eNB\" (dB)", document.getElementById('NF_eNB').value, "", ""],
                ["Required SINR for DL (dB)", document.getElementById('SINR_DL').value, "", ""],
                ["Required SINR for UL (dB)", document.getElementById('SINR_UL').value, "", ""],
                ["Body Loss (dB)", document.getElementById('body_loss').value, "", ""],
                ["Shadow Fading Margin (dB)", document.getElementById('fading_margin').value, "", ""],
                ["Rain Fading (dB)", document.getElementById('rain_ice_margin').value, "", ""],
                ["IM for DL (dB)", document.getElementById('interference_margin_dl').value, "", ""],
                ["IM for UL (dB)", document.getElementById('interference_margin_ul').value, "", ""],
                ["Foliage Loss (dB)", document.getElementById('foliage_loss').value, "", ""],
                ["Penetration Loss (dB)", document.getElementById('penetration_loss').value, "", ""],
                ["Cable Loss (dB)", document.getElementById('cable_loss').value, "", ""],
                ["", "", "", ""],
                ["Calculation Results", "", "", ""],
                ["DL Rx Sensitivity", document.getElementById('rx_sens_dl').textContent, "", ""],
                ["UL Rx Sensitivity", document.getElementById('rx_sens_ul').textContent, "", ""],
                ["DL MAPL", document.getElementById('mapl_dl').textContent, "", ""],
                ["UL MAPL", document.getElementById('mapl_ul').textContent, "", ""],
                ["DL Distance (d3d)", document.getElementById('d3d_dl').textContent, "", ""],
                ["UL Distance (d3d)", document.getElementById('d3d_ul').textContent, "", ""],
                ["DL Site Area", document.getElementById('site_area_dl').textContent, "", ""],
                ["UL Site Area", document.getElementById('site_area_ul').textContent, "", ""],
                ["Required Number of Sites", document.getElementById('total_sites').textContent, "", ""],
                ["", "", "", ""],
                ["Calculation Steps", "", "", ""],
                [document.getElementById('calculation_steps').innerText, "", "", ""]
            ];
            
            const ws = XLSX.utils.aoa_to_sheet(reportData);
            XLSX.utils.book_append_sheet(wb, ws, "Coverage Report");
            
            // Export the Excel file
            XLSX.writeFile(wb, "5G_Coverage_Calculation.xlsx");
        }
        
        function exportToPDF() {
            const { jsPDF } = window.jspdf;
            const doc = new jsPDF();
            
            // Add title
            doc.setFontSize(20);
            doc.text("5G Coverage Dimensioning Report", 105, 20, null, null, 'center');
            
            // Add date
            doc.setFontSize(12);
            doc.text("Generated on: " + new Date().toLocaleString(), 105, 30, null, null, 'center');
            
            // Add input parameters
            doc.setFontSize(14);
            doc.text("Input Parameters", 10, 45);
            doc.setFontSize(10);
            
            const inputs = [
                ["Total Area (km²)", document.getElementById('total_area').value],
                ["Frequency (GHz)", document.getElementById('frequency').value],
                ["Bandwidth (MHz)", document.getElementById('bandwidth').value],
                ["Antenna Configuration", document.getElementById('antenna_config').value],
                ["Propagation Environment", document.getElementById('propagation_env').value],
                ["Scenario", document.getElementById('scenario').value],
                ["UE Max Power (dBm)", document.getElementById('UE_power').value],
                ["UE Antenna Gain (dB)", document.getElementById('UE_gain').value],
                ["NF\"UE\" (dB)", document.getElementById('NF_UE').value],
                ["NF\"eNB\" (dB)", document.getElementById('NF_eNB').value],
                ["Required SINR for DL (dB)", document.getElementById('SINR_DL').value],
                ["Required SINR for UL (dB)", document.getElementById('SINR_UL').value],
                ["Body Loss (dB)", document.getElementById('body_loss').value],
                ["Shadow Fading Margin (dB)", document.getElementById('fading_margin').value],
                ["Rain Fading (dB)", document.getElementById('rain_ice_margin').value],
                ["IM for DL (dB)", document.getElementById('interference_margin_dl').value],
                ["IM for UL (dB)", document.getElementById('interference_margin_ul').value],
                ["Foliage Loss (dB)", document.getElementById('foliage_loss').value],
                ["Penetration Loss (dB)", document.getElementById('penetration_loss').value],
                ["Cable Loss (dB)", document.getElementById('cable_loss').value]
            ];
            
            let yPos = 55;
            inputs.forEach(item => {
                doc.text(`${item[0]}: ${item[1]}`, 10, yPos);
                yPos += 5;
            });
            
            // Add calculation results
            doc.setFontSize(14);
            doc.text("Calculation Results", 10, yPos + 10);
            doc.setFontSize(10);
            
            const results = [
                ["DL Rx Sensitivity", document.getElementById('rx_sens_dl').textContent],
                ["UL Rx Sensitivity", document.getElementById('rx_sens_ul').textContent],
                ["DL MAPL", document.getElementById('mapl_dl').textContent],
                ["UL MAPL", document.getElementById('mapl_ul').textContent],
                ["DL Distance (d3d)", document.getElementById('d3d_dl').textContent],
                ["UL Distance (d3d)", document.getElementById('d3d_ul').textContent],
                ["DL Site Area", document.getElementById('site_area_dl').textContent],
                ["UL Site Area", document.getElementById('site_area_ul').textContent],
                ["Required Number of Sites", document.getElementById('total_sites').textContent]
            ];
            
            yPos += 15;
            results.forEach(item => {
                doc.text(`${item[0]}: ${item[1]}`, 10, yPos);
                yPos += 5;
            });
            
            // Add calculation steps
            doc.setFontSize(14);
            doc.text("Calculation Steps", 10, yPos + 10);
            doc.setFontSize(10);
            
            const steps = document.getElementById('calculation_steps').innerText;
            const stepsLines = steps.split('\n');
            
            yPos += 15;
            stepsLines.forEach(line => {
                if (line.trim() !== '') {
                    doc.text(line, 10, yPos);
                    yPos += 5;
                }
            });
            
            // Save the PDF
            doc.save("5G_Coverage_Calculation.pdf");
        }
        
        function exportToImage() {
            const element = document.querySelector('.card:last-child');
            
            html2canvas(element, {
                scale: 2,
                backgroundColor: '#121212',
                width: element.offsetWidth,
                height: element.offsetHeight
            }).then(canvas => {
                const imgData = canvas.toDataURL('image/png');
                const link = document.createElement('a');
                link.download = '5G_Coverage_Calculation.png';
                link.href = imgData;
                link.click();
            });
        }
    </script>
</body>
</html>
