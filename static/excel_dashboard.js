// ===== Excel Dashboard JavaScript =====

class ExcelDashboard {
    constructor() {
        this.scenarioData = [];
        this.currentSheet = 'Resultaat optim.';
        this.gridData = null;
        this.chart = null;
        this.sheets = [];
        
        this.seriesOrder = ['Laag', 'Hoog', 'Monument laag', 'Monument hoog'];
        this.colors = {
            'Laag': '#6fb43e',
            'Hoog': '#4a4a4a',
            'Monument laag': '#b9d7e2',
            'Monument hoog': '#3d6e1e'
        };
        
        this.init();
    }
    
    async init() {
        await this.loadSheets();
        await this.loadScenarioData();
        await this.loadGridData();
        this.setupUI();
        this.renderChart();
        this.renderDetailTable();
        this.renderParameterControls();
    }
    
    // ===== API Calls =====
    async loadScenarioData() {
        try {
            const response = await fetch('/api/scenario-data');
            this.scenarioData = await response.json();
        } catch (error) {
            console.error('Error loading scenario data:', error);
        }
    }
    
    async loadGridData() {
        try {
            const response = await fetch(`/api/sheet-grid/${this.currentSheet}`);
            this.gridData = await response.json();
        } catch (error) {
            console.error('Error loading grid data:', error);
        }
    }
    
    async loadSheets() {
        try {
            const response = await fetch('/api/sheets');
            this.sheets = await response.json();
        } catch (error) {
            console.error('Error loading sheets:', error);
        }
    }
    
    async updateCell(sheet, row, col, value) {
        try {
            const response = await fetch('/api/update-cell', {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                },
                body: JSON.stringify({
                    sheet: sheet,
                    row: row,
                    col: col,
                    value: value
                })
            });
            
            const result = await response.json();
            if (result.success) {
                this.scenarioData = result.scenarios;
                await this.loadGridData();
                this.renderChart();
                this.renderDetailTable();
                this.renderGrid();
                return true;
            } else {
                console.error('Error updating cell:', result.message);
                return false;
            }
        } catch (error) {
            console.error('Error updating cell:', error);
            return false;
        }
    }
    
    // ===== UI Setup =====
    setupUI() {
        this.setupSeriesChips();
        this.setupModeControls();
        this.setupButtons();
        this.setupSheetTabs();
        this.renderGrid();
    }
    
    setupSeriesChips() {
        const chipHost = document.getElementById('seriesChips');
        chipHost.innerHTML = '';
        
        this.seriesOrder.forEach(name => {
            const chip = document.createElement('button');
            chip.type = 'button';
            chip.className = 'chip';
            chip.dataset.series = name;
            chip.dataset.active = 'true';
            chip.innerHTML = `<span>${name}</span>`;
            chip.addEventListener('click', () => {
                const active = chip.dataset.active === 'true';
                if (active && [...document.querySelectorAll('.chip[data-active=\"true\"]')].length === 1) {
                    return;
                }
                chip.dataset.active = active ? 'false' : 'true';
                this.renderChart();
            });
            chipHost.appendChild(chip);
        });
    }
    
    setupModeControls() {
        document.querySelectorAll('input[name=\"mode\"]').forEach(el => {
            el.addEventListener('change', () => this.renderChart());
        });
    }
    
    setupButtons() {
        document.getElementById('exportPngBtn').addEventListener('click', () => {
            if (!this.chart) return;
            const link = document.createElement('a');
            link.download = 'scenario-chart.png';
            link.href = this.chart.toBase64Image('image/png', 1);
            link.click();
        });
        
        document.getElementById('refreshDataBtn').addEventListener('click', async () => {
            await this.loadScenarioData();
            await this.loadGridData();
            this.renderChart();
            this.renderDetailTable();
            this.renderGrid();
        });
    }
    
    setupSheetTabs() {
        const tabsContainer = document.getElementById('sheetTabs');
        tabsContainer.innerHTML = '';
        
        this.sheets.forEach(sheetName => {
            const tab = document.createElement('div');
            tab.className = `tab ${sheetName === this.currentSheet ? 'active' : ''}`;
            tab.textContent = sheetName;
            tab.addEventListener('click', async () => {
                this.currentSheet = sheetName;
                await this.loadGridData();
                document.querySelectorAll('.tab').forEach(t => t.classList.remove('active'));
                tab.classList.add('active');
                this.renderGrid();
            });
            tabsContainer.appendChild(tab);
        });
    }
    
    // ===== Chart Rendering =====
    renderChart() {
        const ctx = document.getElementById('chart').getContext('2d');
        
        const baseData = this.deriveDataset('resultaat');
        const labels = baseData.map(r => r.scenario);
        const datasets = this.buildDatasets(baseData);
        const stacked = document.querySelector('input[name=\"mode\"]:checked').value === 'stacked';
        
        const metricLabel = 'Resultaat (waarde €)';
        const formatTick = v => new Intl.NumberFormat('nl-NL', {notation: 'compact', compactDisplay: 'short'}).format(v);
        const formatTooltip = (label, val) => `${label}: ` + new Intl.NumberFormat('nl-NL', {style: 'currency', currency: 'EUR', maximumFractionDigits: 0}).format(val);
        
        if (this.chart) {
            this.chart.data.labels = labels;
            this.chart.data.datasets = datasets;
            this.chart.options.scales.x.stacked = stacked;
            this.chart.options.scales.y.stacked = stacked;
            this.chart.options.scales.y.title.text = metricLabel;
            this.chart.update();
        } else {
            this.chart = new Chart(ctx, {
                type: 'bar',
                data: { labels, datasets },
                options: {
                    responsive: true,
                    interaction: { mode: 'index', intersect: false },
                    plugins: {
                        title: { display: true, text: 'Vergelijking scenario\'s' },
                        tooltip: { callbacks: { label: c => formatTooltip(c.dataset.label, c.raw) } },
                        legend: { position: 'bottom' }
                    },
                    scales: {
                        x: { stacked },
                        y: { type: 'linear', stacked, beginAtZero: true, title: { display: true, text: metricLabel }, ticks: { callback: v => formatTick(v) } }
                    }
                }
            });
        }
    }
    
    deriveDataset(metric) {
        return this.scenarioData.map(s => {
            const row = { scenario: s.scenario };
            this.seriesOrder.forEach(k => {
                if (s[metric] && s[metric][k] !== undefined) {
                    row[k] = s[metric][k];
                } else {
                    row[k] = 0;
                }
            });
            return row;
        });
    }
    
    buildDatasets(rows) {
        const activeSeries = this.seriesOrder.filter(s => this.isSeriesActive(s));
        return activeSeries.map(s => ({
            label: s,
            data: rows.map(r => Math.round(r[s] || 0)),
            backgroundColor: this.colors[s] + (document.querySelector('input[name=\"mode\"]:checked').value === 'stacked' ? 'd0' : ''),
            borderColor: this.colors[s],
            borderWidth: 1.2,
            maxBarThickness: 64,
            hoverBorderWidth: 2,
        }));
    }
    
    isSeriesActive(s) {
        const chip = document.querySelector(`.chip[data-series=\"${s}\"]`);
        return chip && chip.dataset.active === 'true';
    }
    
    // ===== Detail Table Rendering =====
    renderDetailTable() {
        const tbody = document.querySelector('#detail-table tbody');
        tbody.innerHTML = '';
        
        const fmtCurr = v => new Intl.NumberFormat('nl-NL', {style: 'currency', currency: 'EUR', maximumFractionDigits: 0}).format(v);
        const fmtPct = v => (v * 100).toLocaleString('nl-NL', {minimumFractionDigits: 1, maximumFractionDigits: 1}) + '%';
        
        this.scenarioData.forEach(scen => {
            // Header row
            const headTr = document.createElement('tr');
            headTr.className = 'scenario-separator';
            headTr.innerHTML = `<td colspan=\"5\" style=\"text-align:left;font-weight:600;background:linear-gradient(90deg,#fafafa,#f1f1f1);\">${scen.scenario}</td>`;
            tbody.appendChild(headTr);
            
            // Resultaat row
            if (scen.resultaat) {
                const resTr = document.createElement('tr');
                resTr.innerHTML = `<td>resultaat</td>` + this.seriesOrder.map(k => `<td>${fmtCurr(scen.resultaat[k] || 0)}</td>`).join('');
                tbody.appendChild(resTr);
            }
            
            // Yield row
            if (scen.yield) {
                const yieldTr = document.createElement('tr');
                yieldTr.innerHTML = `<td>Yield</td>` + this.seriesOrder.map(k => `<td>${((scen.yield[k] || 0) * 100).toLocaleString('nl-NL', {minimumFractionDigits: 2, maximumFractionDigits: 2})}%</td>`).join('');
                tbody.appendChild(yieldTr);
            }
            
            // Stichtingskosten row
            if (scen.stichting_m2) {
                const stTr = document.createElement('tr');
                stTr.innerHTML = `<td>Stichtingskosten per m² bvo</td>` + this.seriesOrder.map(k => `<td>${fmtCurr(scen.stichting_m2[k] || 0)}</td>`).join('');
                tbody.appendChild(stTr);
            }
            
            // Maand huur row
            if (scen.maandhuur) {
                const huurTr = document.createElement('tr');
                huurTr.innerHTML = `<td>Maand huur</td>` + this.seriesOrder.map(k => `<td>${fmtCurr(scen.maandhuur[k] || 0)}</td>`).join('');
                tbody.appendChild(huurTr);
            }
            
            // Ratio row
            if (scen.maandhuur && scen.stichting_m2 && scen.bvo) {
                const ratioTr = document.createElement('tr');
                ratioTr.innerHTML = `<td>maandhuur/investering</td>` + this.seriesOrder.map(k => {
                    const invest = (scen.stichting_m2[k] || 0) * scen.bvo;
                    const ratio = invest > 0 ? (scen.maandhuur[k] || 0) / invest : 0;
                    return `<td>${fmtPct(ratio)}</td>`;
                }).join('');
                tbody.appendChild(ratioTr);
            }
            
            // Spacer row
            const spacer = document.createElement('tr');
            spacer.innerHTML = '<td style=\"border-bottom:0;height:.4rem;\"></td><td style=\"border-bottom:0;\"></td><td style=\"border-bottom:0;\"></td><td style=\"border-bottom:0;\"></td><td style=\"border-bottom:0;\"></td>';
            tbody.appendChild(spacer);
        });
    }
    
    // ===== Parameter Controls =====
    renderParameterControls() {
        const container = document.getElementById('parameterContainer');
        container.innerHTML = '';
        
        this.scenarioData.forEach((scen, index) => {
            const details = document.createElement('details');
            details.open = true;
            
            const summary = document.createElement('summary');
            summary.textContent = scen.scenario;
            details.appendChild(summary);
            
            // BVO input
            const bvoGroup = document.createElement('div');
            bvoGroup.className = 'bvo-input-group';
            bvoGroup.innerHTML = `<label for=\"bvo_${index}\">BVO</label>`;
            const bvoInput = document.createElement('input');
            bvoInput.type = 'number';
            bvoInput.id = `bvo_${index}`;
            bvoInput.value = scen.bvo || 7654;
            bvoInput.dataset.scenarioIndex = index;
            bvoInput.dataset.metric = 'bvo';
            bvoGroup.appendChild(bvoInput);
            details.appendChild(bvoGroup);
            
            // Parameter inputs
            const simpleWrapper = document.createElement('div');
            simpleWrapper.className = 'param-grid';
            
            // Use first available value as representative
            const maandhuurVal = scen.maandhuur ? (scen.maandhuur['Laag'] || Object.values(scen.maandhuur)[0] || 0) : 0;
            const yieldVal = scen.yield ? ((scen.yield['Laag'] || Object.values(scen.yield)[0] || 0) * 100) : 4.75;
            const stichtingVal = scen.stichting_m2 ? (scen.stichting_m2['Laag'] || Object.values(scen.stichting_m2)[0] || 0) : 0;
            
            simpleWrapper.innerHTML = `
                <span>Maand huur</span><input type=\"number\" value=\"${maandhuurVal}\" data-scenario-index=\"${index}\" data-metric=\"maandhuur_all\" style=\"grid-column: span 4;\">
                <span>Yield %</span><input type=\"number\" value=\"${yieldVal.toFixed(2)}\" step=\"0.01\" data-scenario-index=\"${index}\" data-metric=\"yield_all\" style=\"grid-column: span 4;\">
                <span>€ / m²</span><input type=\"number\" value=\"${stichtingVal}\" data-scenario-index=\"${index}\" data-metric=\"stichting_m2_all\" style=\"grid-column: span 4;\">
            `;
            details.appendChild(simpleWrapper);
            container.appendChild(details);
        });
        
        // Add event listeners
        container.addEventListener('input', (e) => this.handleParameterChange(e));
    }
    
    handleParameterChange(e) {
        if (e.target.tagName !== 'INPUT') return;
        
        const ds = e.target.dataset;
        const scenarioIndex = parseInt(ds.scenarioIndex);
        const metric = ds.metric;
        let value = parseFloat(e.target.value.replace(',', '.'));
        if (isNaN(value)) value = 0;
        
        const scenario = this.scenarioData[scenarioIndex];
        
        if (metric === 'bvo') {
            scenario.bvo = value;
        } else if (metric === 'maandhuur_all') {
            if (!scenario.maandhuur) scenario.maandhuur = {};
            this.seriesOrder.forEach(v => { scenario.maandhuur[v] = value; });
        } else if (metric === 'yield_all') {
            if (!scenario.yield) scenario.yield = {};
            this.seriesOrder.forEach(v => { scenario.yield[v] = value / 100; });
        } else if (metric === 'stichting_m2_all') {
            if (!scenario.stichting_m2) scenario.stichting_m2 = {};
            this.seriesOrder.forEach(v => { scenario.stichting_m2[v] = value; });
        }
        
        this.recomputeScenario(scenario);
        this.renderChart();
        this.renderDetailTable();
    }
    
    recomputeScenario(scen) {
        if (!scen.resultaat) scen.resultaat = {};
        
        this.seriesOrder.forEach(v => {
            const y = (scen.yield && scen.yield[v]) || 0.0475;
            const maand = (scen.maandhuur && scen.maandhuur[v]) || 0;
            const jaarhuur = maand * 12;
            const stichtingTot = ((scen.stichting_m2 && scen.stichting_m2[v]) || 0) * (scen.bvo || 0);
            scen.resultaat[v] = y > 0 ? (jaarhuur / y) - stichtingTot : 0;
        });
    }
    
    // ===== Excel Grid Rendering =====
    renderGrid() {
        if (!this.gridData) return;
        
        const table = document.getElementById('excel-table');
        const header = document.getElementById('excel-header');
        const body = document.getElementById('excel-body');
        
        // Clear existing content
        header.innerHTML = '';
        body.innerHTML = '';
        
        // Create header row
        const headerRow = document.createElement('tr');
        headerRow.appendChild(document.createElement('th')); // Empty corner cell
        
        this.gridData.headers.forEach(colName => {
            const th = document.createElement('th');
            th.textContent = colName;
            headerRow.appendChild(th);
        });
        header.appendChild(headerRow);
        
        // Create data rows
        this.gridData.grid.forEach((rowData, rowIndex) => {
            const tr = document.createElement('tr');
            
            // Row header
            const rowHeader = document.createElement('td');
            rowHeader.className = 'row-header';
            rowHeader.textContent = rowIndex + 1;
            tr.appendChild(rowHeader);
            
            // Data cells
            rowData.forEach((cellData, colIndex) => {
                const td = document.createElement('td');
                if (cellData.is_formula) {
                    td.className = 'formula-cell';
                }
                
                const input = document.createElement('input');
                input.className = 'cell-input';
                input.type = 'text';
                input.value = cellData.display_value;
                input.title = cellData.is_formula ? `Formula: ${cellData.raw_value}\nResult: ${cellData.calculated_value}` : '';
                
                input.addEventListener('blur', async () => {
                    if (input.value !== cellData.display_value) {
                        const success = await this.updateCell(
                            this.currentSheet,
                            cellData.row,
                            cellData.col,
                            input.value
                        );
                        if (!success) {
                            input.value = cellData.display_value; // Revert on error
                        }
                    }
                });
                
                input.addEventListener('keydown', (e) => {
                    if (e.key === 'Enter') {
                        input.blur();
                    }
                });
                
                td.appendChild(input);
                tr.appendChild(td);
            });
            
            body.appendChild(tr);
        });
    }
}

// Initialize dashboard when DOM is loaded
document.addEventListener('DOMContentLoaded', () => {
    new ExcelDashboard();
});