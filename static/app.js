// Frontend controller for the spreadsheet records console

document.addEventListener("DOMContentLoaded", () => {
    // Navigation controls
    const navButtons = document.querySelectorAll(".nav-btn");
    const tabs = document.querySelectorAll(".tab-content");
    const tabTitle = document.getElementById("tab-title");
    const tabSubtitle = document.getElementById("tab-subtitle");
    
    // API endpoints parameters
    const directoryInput = document.getElementById("directory-input");
    const currentDirBadge = document.getElementById("current-dir-badge");
    const exportExcelPath = document.getElementById("export-excel-path");
    const exportConnString = document.getElementById("export-conn-string");
    
    // Log console
    const logConsole = document.getElementById("log-console");
    const btnClearLogs = document.getElementById("clear-logs");
    
    // Stats & Actions
    const btnScan = document.getElementById("btn-scan");
    const btnConsolidate = document.getElementById("btn-consolidate");
    const statFilesCount = document.getElementById("stat-files-count");
    const statDbStatus = document.getElementById("stat-db-status");
    const statExcelStatus = document.getElementById("stat-excel-status");
    const downloadGroup = document.getElementById("download-group");
    const filesTableBody = document.getElementById("files-table-body");
    
    // Data Viewer Tab
    const viewerSearch = document.getElementById("viewer-search");
    const viewerCount = document.getElementById("viewer-count");
    const mainDataTableBody = document.getElementById("main-data-table-body");
    let viewerData = []; // Store raw viewer rows for local filtering
    
    // SQL Console Tab
    const sqlSnippets = document.getElementById("sql-snippets");
    const sqlQueryEditor = document.getElementById("sql-query-editor");
    const btnRunQuery = document.getElementById("btn-run-query");
    const queryExecutionTime = document.getElementById("query-execution-time");
    const queryRowCount = document.getElementById("query-row-count");
    const sqlResultsThead = document.getElementById("sql-results-thead");
    const sqlResultsTbody = document.getElementById("sql-results-tbody");
    
    // Global variable for default directory
    let defaultDirectory = "";

    // 1. Initial status load
    function loadStatus() {
        addLog("Carregando status do servidor...", "info");
        fetch("/api/status")
            .then(res => res.json())
            .then(data => {
                defaultDirectory = data.default_directory;
                directoryInput.value = defaultDirectory;
                currentDirBadge.textContent = truncatePath(defaultDirectory);
                currentDirBadge.title = defaultDirectory;
                
                // Update export instructions dynamically
                exportExcelPath.textContent = `${defaultDirectory}\\records_consolidated.xlsx`;
                exportConnString.textContent = `driver={SQLite3 ODBC Driver};database=${defaultDirectory}\\records.db`;
                
                statFilesCount.textContent = data.excel_files_count;
                
                updateStatusBadge(statDbStatus, data.database_created);
                updateStatusBadge(statExcelStatus, data.excel_created);
                
                if (data.database_created || data.excel_created) {
                    downloadGroup.classList.remove("hidden");
                } else {
                    downloadGroup.classList.add("hidden");
                }
                
                // Populate files table with files found initially
                if (data.excel_files && data.excel_files.length > 0) {
                    filesTableBody.innerHTML = "";
                    data.excel_files.forEach(file => {
                        const tr = document.createElement("tr");
                        tr.innerHTML = `
                            <td><i class="fa-regular fa-file-excel text-success"></i> <strong>${file}</strong></td>
                            <td colspan="3" class="text-muted text-center">Clique em "Escanear" para inspecionar abas candidate.</td>
                        `;
                        filesTableBody.appendChild(tr);
                    });
                }
                
                addLog("Servidor pronto. Pasta padrão carregada.", "success");
            })
            .catch(err => {
                addLog(`Erro ao carregar status do servidor: ${err.message}`, "error");
            });
    }

    // Tab Switching Logic
    navButtons.forEach(btn => {
        btn.addEventListener("click", () => {
            const targetTab = btn.getAttribute("data-tab");
            
            navButtons.forEach(b => b.classList.remove("active"));
            tabs.forEach(t => t.classList.remove("active"));
            
            btn.classList.add("active");
            document.getElementById(`tab-${targetTab}`).classList.add("active");
            
            // Dynamic Header titles
            switch(targetTab) {
                case "dashboard":
                    tabTitle.textContent = "Painel de Controle";
                    tabSubtitle.textContent = "Monitore pastas, raspe planilhas e gerencie sua base consolidada";
                    break;
                case "viewer":
                    tabTitle.textContent = "Visualizar Dados";
                    tabSubtitle.textContent = "Consulte todos os registros extraídos na base de dados consolidada";
                    // Auto load visualizer table
                    loadViewerData();
                    break;
                case "sql":
                    tabTitle.textContent = "Console SQL Sandbox";
                    tabSubtitle.textContent = "Execute consultas SQLite personalizadas e manipule tabelas";
                    break;
                case "export":
                    tabTitle.textContent = "Exportação de Dados";
                    tabSubtitle.textContent = "Use os arquivos gerados em ferramentas de análise";
                    break;
            }
        });
    });

    // Truncate folder path for display badge
    function truncatePath(path) {
        if (!path) return "Não configurado";
        if (path.length <= 40) return path;
        return "..." + path.substring(path.length - 37);
    }

    // Helper: update status indicator badges
    function updateStatusBadge(element, exists) {
        if (exists) {
            element.innerHTML = `<span class="text-success"><i class="fa-solid fa-circle-check"></i> Criado</span>`;
        } else {
            element.innerHTML = `<span class="text-danger"><i class="fa-solid fa-circle-xmark"></i> Pendente</span>`;
        }
    }

    // Helper: Log console lines
    function addLog(text, type = "system") {
        const line = document.createElement("div");
        line.className = `log-line ${type}`;
        const time = new Date().toLocaleTimeString();
        line.innerHTML = `[${time}] ${text}`;
        logConsole.appendChild(line);
        logConsole.scrollTop = logConsole.scrollHeight;
    }

    btnClearLogs.addEventListener("click", () => {
        logConsole.innerHTML = "";
        addLog("Console de logs limpo.", "system");
    });

    // 2. Scan Directory endpoint call
    btnScan.addEventListener("click", () => {
        const dir = directoryInput.value.trim() || defaultDirectory;
        if (!dir) {
            addLog("Por favor, digite um diretório válido.", "warning");
            return;
        }
        
        btnScan.disabled = true;
        btnScan.innerHTML = `<i class="fa-solid fa-spinner fa-spin"></i> Escaneando...`;
        addLog(`Escaneando diretório: ${dir}...`, "info");
        
        fetch("/api/scan", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ directory: dir })
        })
        .then(res => res.json())
        .then(data => {
            btnScan.disabled = false;
            btnScan.innerHTML = `<i class="fa-solid fa-magnifying-glass"></i> Escanear`;
            
            if (!data.success) {
                addLog(`Falha ao escanear: ${data.error}`, "error");
                return;
            }
            
            addLog(`Varredura concluída. ${data.files.length} arquivos analisados.`, "success");
            
            // Build files table body
            filesTableBody.innerHTML = "";
            let candidateCount = 0;
            
            if (data.files.length === 0) {
                filesTableBody.innerHTML = `<tr><td colspan="4" class="text-center text-muted">Nenhum arquivo .xlsx encontrado nesta pasta.</td></tr>`;
                return;
            }
            
            data.files.forEach(file => {
                const tr = document.createElement("tr");
                
                if (file.error) {
                    tr.innerHTML = `
                        <td class="text-danger"><i class="fa-solid fa-triangle-exclamation"></i> <strong>${file.filename}</strong></td>
                        <td colspan="3" class="text-danger font-mono small">${file.error}</td>
                    `;
                } else {
                    candidateCount += file.candidate_sheets.length;
                    const entityList = file.candidate_sheets.join(", ") || '<span class="text-muted">Nenhum candidato</span>';
                    const ignoredList = file.ignored_sheets.join(", ") || '<span class="text-muted">Nenhuma aba</span>';
                    
                    tr.innerHTML = `
                        <td><i class="fa-regular fa-file-excel text-success"></i> <strong>${file.filename}</strong></td>
                        <td>${file.total_sheets}</td>
                        <td class="text-success small">${entityList}</td>
                        <td class="text-muted small">${ignoredList}</td>
                    `;
                }
                filesTableBody.appendChild(tr);
            });
            
            statFilesCount.textContent = data.files.length;
            addLog(`Total de abas qualificadas para importação: ${candidateCount}`, "success");
        })
        .catch(err => {
            btnScan.disabled = false;
            btnScan.innerHTML = `<i class="fa-solid fa-magnifying-glass"></i> Escanear`;
            addLog(`Erro ao escanear diretório: ${err.message}`, "error");
        });
    });

    // 3. Consolidate directory endpoint call
    btnConsolidate.addEventListener("click", () => {
        const dir = directoryInput.value.trim() || defaultDirectory;
        if (!dir) {
            addLog("Por favor, selecione um diretório válido.", "warning");
            return;
        }
        
        btnConsolidate.disabled = true;
        btnConsolidate.innerHTML = `<i class="fa-solid fa-spinner fa-spin"></i> CONSOLIDANDO DADOS...`;
        addLog(`Iniciando consolidação dos arquivos em '${dir}'...`, "info");
        
        fetch("/api/consolidate", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ directory: dir })
        })
        .then(res => res.json())
        .then(data => {
            btnConsolidate.disabled = false;
            btnConsolidate.innerHTML = `<i class="fa-solid fa-play"></i> INICIAR CONSOLIDAÇÃO`;
            
            if (!data.success) {
                addLog(`Falha na consolidação: ${data.error}`, "error");
                return;
            }
            
            const stats = data.stats;
            addLog(`Consolidação concluída com SUCESSO!`, "success");
            addLog(`Registros processados e salvos: ${stats.total_rows}`, "success");
            addLog(`Entidades detectadas: ${stats.entities_count} (${stats.entities.join(", ")})`, "info");
            addLog(`Revisores mapeados: ${stats.reviewers_count}`, "info");
            addLog(`Ciclos detectados: ${stats.cycles_count}`, "info");
            
            // Refresh general status UI
            loadStatus();
            
            // Add a small bounce/success effect to stats indicators
            const statuses = [statDbStatus, statExcelStatus];
            statuses.forEach(s => {
                s.style.transform = "scale(1.2)";
                setTimeout(() => s.style.transform = "scale(1)", 300);
            });
        })
        .catch(err => {
            btnConsolidate.disabled = false;
            btnConsolidate.innerHTML = `<i class="fa-solid fa-play"></i> INICIAR CONSOLIDAÇÃO`;
            addLog(`Erro ao consolidar base de dados: ${err.message}`, "error");
        });
    });

    // 4. Data Viewer Logic
    function loadViewerData() {
        mainDataTableBody.innerHTML = `<tr><td colspan="6" class="text-center"><i class="fa-solid fa-spinner fa-spin"></i> Carregando registros da base de dados...</td></tr>`;
        
        // We reuse the query endpoint to pull all data
        fetch("/api/query", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ query: 'SELECT * FROM records ORDER BY "Entity", "Cycle", "Question ID";' })
        })
        .then(res => res.json())
        .then(data => {
            if (!data.success) {
                mainDataTableBody.innerHTML = `<tr><td colspan="6" class="text-center text-danger"><i class="fa-solid fa-triangle-exclamation"></i> ${data.error}</td></tr>`;
                viewerCount.textContent = "Total: 0 registros";
                return;
            }
            
            // Map rows to a more structured JSON format
            const columns = data.columns;
            viewerData = data.rows.map(row => {
                const item = {};
                columns.forEach((col, idx) => {
                    item[col] = row[idx];
                });
                return item;
            });
            
            viewerCount.textContent = `Total: ${viewerData.length} registros`;
            renderViewerRows(viewerData);
        })
        .catch(err => {
            mainDataTableBody.innerHTML = `<tr><td colspan="6" class="text-center text-danger"><i class="fa-solid fa-triangle-exclamation"></i> Erro na requisição: ${err.message}</td></tr>`;
            viewerCount.textContent = "Total: 0 registros";
        });
    }

    function renderViewerRows(items) {
        if (items.length === 0) {
            mainDataTableBody.innerHTML = `<tr><td colspan="6" class="text-center text-muted">Nenhum registro corresponde aos filtros de busca.</td></tr>`;
            return;
        }
        
        mainDataTableBody.innerHTML = "";
        items.forEach(item => {
            const tr = document.createElement("tr");
            
            // Formatting score styling based on value
            const score = item["Score"];
            let scoreClass = "";
            if (score >= 9) scoreClass = "text-success font-weight-bold";
            else if (score >= 7) scoreClass = "text-info";
            else if (score >= 5) scoreClass = "text-warning";
            else scoreClass = "text-danger";
            
            tr.innerHTML = `
                <td><strong>${item["Entity"] || ''}</strong></td>
                <td>${item["Reviewer"] || 'Unknown'}</td>
                <td><span class="badge-wave">${item["Cycle"] || ''}</span></td>
                <td><code>#${item["Question ID"] || ''}</code></td>
                <td>${item["Question"] || ''}</td>
                <td class="text-center ${scoreClass}"><strong>${score !== null ? score.toFixed(1) : '-'}</strong></td>
            `;
            mainDataTableBody.appendChild(tr);
        });
    }

    // Local Search Filter in Data Viewer
    viewerSearch.addEventListener("input", () => {
        const query = viewerSearch.value.toLowerCase().trim();
        if (!query) {
            renderViewerRows(viewerData);
            viewerCount.textContent = `Total: ${viewerData.length} registros`;
            return;
        }
        
        const filtered = viewerData.filter(item => {
            const entity = (item["Entity"] || '').toLowerCase();
            const reviewer = (item["Reviewer"] || '').toLowerCase();
            const cycle = (item["Cycle"] || '').toLowerCase();
            const qtext = (item["Question"] || '').toLowerCase();
            const qid = String(item["Question ID"] || '');
            
            return entity.includes(query) || reviewer.includes(query) || cycle.includes(query) || qtext.includes(query) || qid.includes(query);
        });
        
        renderViewerRows(filtered);
        viewerCount.textContent = `Filtrado: ${filtered.length} de ${viewerData.length}`;
    });

    // 5. SQL Console Sandbox Logic
    // Snippet Select change loader
    sqlSnippets.addEventListener("change", () => {
        const snippet = sqlSnippets.value;
        if (snippet) {
            sqlQueryEditor.value = snippet;
        }
    });

    function executeSQLQuery() {
        const queryText = sqlQueryEditor.value.trim();
        if (!queryText) {
            alert("Escreva uma consulta SQL primeiro.");
            return;
        }
        
        btnRunQuery.disabled = true;
        btnRunQuery.innerHTML = `<i class="fa-solid fa-spinner fa-spin"></i> Executando...`;
        
        const startTime = performance.now();
        
        fetch("/api/query", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ query: queryText })
        })
        .then(res => res.json())
        .then(data => {
            btnRunQuery.disabled = false;
            btnRunQuery.innerHTML = `<i class="fa-solid fa-play"></i> Executar Query (F5)`;
            
            const endTime = performance.now();
            const duration = (endTime - startTime).toFixed(0);
            queryExecutionTime.textContent = `Concluído em ${duration}ms`;
            
            if (!data.success) {
                queryRowCount.textContent = "Erro";
                queryRowCount.className = "badge text-danger";
                
                sqlResultsThead.innerHTML = `<tr><th>Erro de Sintaxe / Execução</th></tr>`;
                sqlResultsTbody.innerHTML = `
                    <tr>
                        <td class="text-danger font-mono" style="white-space: pre-wrap; word-break: break-word;">${data.error}</td>
                    </tr>
                `;
                return;
            }
            
            queryRowCount.textContent = `${data.total_rows} linhas`;
            queryRowCount.className = "badge";
            
            // Build Table headers
            sqlResultsThead.innerHTML = "";
            const trHead = document.createElement("tr");
            data.columns.forEach(col => {
                const th = document.createElement("th");
                th.textContent = col;
                trHead.appendChild(th);
            });
            sqlResultsThead.appendChild(trHead);
            
            // Build Table body
            sqlResultsTbody.innerHTML = "";
            if (data.rows.length === 0) {
                sqlResultsTbody.innerHTML = `<tr><td colspan="${data.columns.length}" class="text-center text-muted">A consulta retornou 0 registros.</td></tr>`;
                return;
            }
            
            data.rows.forEach(row => {
                const tr = document.createElement("tr");
                row.forEach(val => {
                    const td = document.createElement("td");
                    if (val === null) {
                        td.innerHTML = `<span class="text-muted italic">NULL</span>`;
                    } else if (typeof val === "number") {
                        td.textContent = Number.isInteger(val) ? val : val.toFixed(2);
                    } else {
                        td.textContent = val;
                    }
                    tr.appendChild(td);
                });
                sqlResultsTbody.appendChild(tr);
            });
        })
        .catch(err => {
            btnRunQuery.disabled = false;
            btnRunQuery.innerHTML = `<i class="fa-solid fa-play"></i> Executar Query (F5)`;
            queryRowCount.textContent = "Erro na Rede";
            sqlResultsThead.innerHTML = `<tr><th>Falha na Conexão</th></tr>`;
            sqlResultsTbody.innerHTML = `<tr><td class="text-danger">${err.message}</td></tr>`;
        });
    }

    btnRunQuery.addEventListener("click", executeSQLQuery);

    // Global Key Listener (F5 to execute query in SQL Sandbox)
    document.addEventListener("keydown", (e) => {
        const isSqlTabActive = document.getElementById("tab-sql").classList.contains("active");
        if (e.key === "F5" && isSqlTabActive) {
            e.preventDefault(); // Stop page refresh
            executeSQLQuery();
        }
    });

    // 6. Clipboard Copy utility
    const copyButtons = document.querySelectorAll(".btn-copy-code");
    copyButtons.forEach(btn => {
        btn.addEventListener("click", () => {
            const targetId = btn.getAttribute("data-target");
            const codeEl = document.getElementById(targetId);
            if (codeEl) {
                navigator.clipboard.writeText(codeEl.textContent)
                    .then(() => {
                        const originalHtml = btn.innerHTML;
                        btn.innerHTML = `<i class="fa-solid fa-check text-success"></i>`;
                        setTimeout(() => {
                            btn.innerHTML = originalHtml;
                        }, 1500);
                    })
                    .catch(err => console.error("Falha ao copiar: ", err));
            }
        });
    });

    // Execute first load
    loadStatus();
});
