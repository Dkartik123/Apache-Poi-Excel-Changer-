document.addEventListener('DOMContentLoaded', function() {
    const dropZone = document.getElementById('dropZone');
    const fileInput = document.getElementById('fileInput');
    const filesContainer = document.getElementById('filesContainer');
    const filesList = document.getElementById('filesList');
    const processBtn = document.getElementById('processBtn');
    const clearBtn = document.getElementById('clearBtn');
    const applyAllBtn = document.getElementById('applyAllBtn');
    const batchValue = document.getElementById('batchValue');
    const loading = document.getElementById('loading');
    const loadingText = document.getElementById('loadingText');
    const message = document.getElementById('message');
    const progressBar = document.getElementById('progressBar');
    const progressFill = document.getElementById('progressFill');

    let files = [];
    let allSummaries = []; // Хранит итоговые данные по всем файлам

    // Drop zone events
    dropZone.addEventListener('click', () => fileInput.click());

    dropZone.addEventListener('dragover', (e) => {
        e.preventDefault();
        dropZone.classList.add('dragover');
    });

    dropZone.addEventListener('dragleave', () => {
        dropZone.classList.remove('dragover');
    });

    dropZone.addEventListener('drop', (e) => {
        e.preventDefault();
        dropZone.classList.remove('dragover');
        handleFiles(e.dataTransfer.files);
    });

    fileInput.addEventListener('change', () => {
        handleFiles(fileInput.files);
    });

    function handleFiles(newFiles) {
        for (let file of newFiles) {
            if (file.name.endsWith('.xls') || file.name.endsWith('.xlsx')) {
                // Check if file already added
                if (!files.find(f => f.file.name === file.name)) {
                    const fileItem = {
                        file: file,
                        value: '',
                        status: 'pending', // pending, processing, success, error
                        summaryRows: [],   // Данные Kokku
                        loading: true      // Загружаются данные preview
                    };
                    files.push(fileItem);
                    
                    // Загружаем preview данные
                    loadPreviewData(fileItem, files.length - 1);
                }
            }
        }
        renderFilesList();
        updateDropZone();
    }

    async function loadPreviewData(fileItem, index) {
        try {
            const formData = new FormData();
            formData.append('file', fileItem.file);
            
            const response = await fetch('/api/excel/preview', {
                method: 'POST',
                body: formData
            });
            
            if (response.ok) {
                const data = await response.json();
                fileItem.summaryRows = data.summaryRows || [];
            }
        } catch (error) {
            console.error('Error loading preview:', error);
        }
        
        fileItem.loading = false;
        renderFilesList();
    }

    function updateDropZone() {
        if (files.length > 0) {
            dropZone.classList.add('has-files');
            filesContainer.style.display = 'block';
        } else {
            dropZone.classList.remove('has-files');
            filesContainer.style.display = 'none';
        }
    }

    function renderFilesList() {
        filesList.innerHTML = '';
        
        // Заголовки колонок для таблицы Kokku
        const headers = ['Kogus', 'Allahindlus', 'Summa km-ta', '% KM', 'KM', 'Summa km-ga', 'Makstud sularaha', 'Makstud kaardiga', 'Kinkekaardid'];
        
        files.forEach((item, index) => {
            const div = document.createElement('div');
            div.className = 'file-item-container';
            
            // Основная информация о файле
            let html = `
                <div class="file-item">
                    <span class="file-icon">📄</span>
                    <div class="file-info">
                        <div class="file-name">${item.file.name}</div>
                        <div class="file-size">${formatFileSize(item.file.size)}</div>
                    </div>
                    <span class="file-status" data-index="${index}">${getStatusIcon(item.status)}</span>
                    <button type="button" class="file-remove" data-index="${index}">×</button>
                </div>
            `;
            
            // Таблица с данными Kokku (редактируемая)
            if (item.loading) {
                html += `<div class="file-summary loading-summary">⏳ Загрузка данных...</div>`;
            } else if (item.summaryRows && item.summaryRows.length > 0) {
                html += `<div class="file-summary">
                    <div class="summary-hint">💡 Значения можно редактировать</div>
                    <table class="summary-table-inline">
                        <thead>
                            <tr>
                                <th>Секция</th>
                                ${headers.map(h => `<th>${h}</th>`).join('')}
                            </tr>
                        </thead>
                        <tbody>`;
                
                item.summaryRows.forEach((row, rowIdx) => {
                    // Sissetulek не показываем
                    if (row.sectionName === 'Sissetulek') {
                        return;
                    }
                    
                    // Tagastus - только для просмотра (не редактируется)
                    if (row.sectionName === 'Tagastus') {
                        html += `<tr class="readonly-row">
                            <td class="section-name">${row.sectionName}</td>
                            ${row.values.map(v => `<td class="readonly-cell">${formatNumber(v)}</td>`).join('')}
                        </tr>`;
                        return;
                    }
                    
                    // Müügid (Tsekk) - редактируется
                    html += `<tr>
                        <td class="section-name">${row.sectionName}</td>
                        ${row.values.map((v, colIdx) => 
                            `<td><input type="number" step="0.01" class="editable-cell" 
                                data-file="${index}" data-row="${rowIdx}" data-col="${colIdx}"
                                value="${v || ''}"></td>`
                        ).join('')}
                    </tr>`;
                });
                
                html += `</tbody></table></div>`;
            } else {
                html += `<div class="file-summary no-data">ℹ️ Нет данных Kokku</div>`;
            }
            
            div.innerHTML = html;
            filesList.appendChild(div);
        });

        // Обработчик для редактируемых ячеек Kokku
        document.querySelectorAll('.editable-cell').forEach(input => {
            input.addEventListener('change', (e) => {
                const fileIdx = parseInt(e.target.dataset.file);
                const rowIdx = parseInt(e.target.dataset.row);
                const colIdx = parseInt(e.target.dataset.col);
                const newValue = parseFloat(e.target.value) || 0;
                
                if (files[fileIdx] && files[fileIdx].summaryRows && files[fileIdx].summaryRows[rowIdx]) {
                    files[fileIdx].summaryRows[rowIdx].values[colIdx] = newValue;
                    e.target.classList.add('modified');
                    console.log(`Updated file ${fileIdx}, row ${rowIdx}, col ${colIdx} to ${newValue}`);
                }
            });
        });

        document.querySelectorAll('.file-remove').forEach(btn => {
            btn.addEventListener('click', (e) => {
                const index = parseInt(e.target.dataset.index);
                files.splice(index, 1);
                renderFilesList();
                updateDropZone();
            });
        });
    }

    function getStatusIcon(status) {
        switch(status) {
            case 'processing': return '⏳';
            case 'success': return '✅';
            case 'error': return '❌';
            default: return '';
        }
    }

    function updateFileStatus(index, status) {
        files[index].status = status;
        const statusEl = document.querySelector(`.file-status[data-index="${index}"]`);
        if (statusEl) {
            statusEl.textContent = getStatusIcon(status);
        }
    }

    // Apply value to all files - Makstud sularaha (column 6)
    applyAllBtn.addEventListener('click', () => {
        const value = parseFloat(batchValue.value);
        if (!isNaN(value)) {
            files.forEach((item, index) => {
                // Применяем к Müügid (Tsekk) -> Makstud sularaha (строка 0, колонка 6)
                if (item.summaryRows && item.summaryRows[0] && item.summaryRows[0].values) {
                    item.summaryRows[0].values[6] = value;
                }
            });
            renderFilesList();
        }
    });

    // Clear all files
    clearBtn.addEventListener('click', () => {
        files = [];
        allSummaries = [];
        renderFilesList();
        updateDropZone();
        hideMessage();
        const summaryContainer = document.getElementById('summaryContainer');
        if (summaryContainer) summaryContainer.style.display = 'none';
    });

    // Process all files
    processBtn.addEventListener('click', async () => {
        // Validate all files have summaryRows loaded
        const notLoaded = files.filter(f => !f.summaryRows || f.summaryRows.length === 0);
        if (notLoaded.length > 0) {
            showMessage(`❌ Дождитесь загрузки данных (${notLoaded.length} файлов загружаются)`, 'error');
            return;
        }

        processBtn.disabled = true;
        loading.classList.add('visible');
        progressBar.classList.add('visible');
        hideMessage();
        allSummaries = []; // Сброс итогов
        const summaryContainer = document.getElementById('summaryContainer');
        if (summaryContainer) summaryContainer.style.display = 'none';

        let processed = 0;
        let successful = 0;
        let failed = 0;

        for (let i = 0; i < files.length; i++) {
            const item = files[i];
            updateFileStatus(i, 'processing');
            loadingText.textContent = `Обработка ${i + 1} из ${files.length}: ${item.file.name}`;
            
            try {
                const formData = new FormData();
                formData.append('file', item.file);
                
                // Берём значение из Makstud sularaha (колонка 6) первой строки (Müügid (Tsekk))
                let newValue = 0;
                if (item.summaryRows && item.summaryRows.length > 0 && item.summaryRows[0].values) {
                    newValue = item.summaryRows[0].values[6] || 0;
                }
                formData.append('newValue', newValue);
                
                // Отправляем отредактированные данные Kokku
                if (item.summaryRows && item.summaryRows.length > 0) {
                    formData.append('editedSummaryRows', JSON.stringify(item.summaryRows));
                }

                const response = await fetch('/api/excel/process', {
                    method: 'POST',
                    body: formData
                });

                if (response.ok) {
                    const data = await response.json();
                    
                    // Сохраняем итоговые строки
                    if (data.summaryRows && data.summaryRows.length > 0) {
                        allSummaries.push({
                            fileName: item.file.name,
                            summaryRows: data.summaryRows
                        });
                    }
                    
                    // Скачиваем файл из base64
                    downloadFileFromBase64(data.fileData, data.fileName);
                    updateFileStatus(i, 'success');
                    successful++;
                } else {
                    const errorData = await response.json();
                    console.error(`Error processing ${item.file.name}:`, errorData);
                    updateFileStatus(i, 'error');
                    failed++;
                }
            } catch (error) {
                console.error(`Error processing ${item.file.name}:`, error);
                updateFileStatus(i, 'error');
                failed++;
            }

            processed++;
            progressFill.style.width = `${(processed / files.length) * 100}%`;
        }

        loading.classList.remove('visible');
        processBtn.disabled = false;

        // Показываем итоговые данные
        if (allSummaries.length > 0) {
            renderSummaryTable(allSummaries);
        }

        if (failed === 0) {
            showMessage(`✅ Успешно обработано ${successful} файлов!`, 'success');
        } else {
            showMessage(`⚠️ Обработано: ${successful} успешно, ${failed} с ошибками`, 'error');
        }
    });

    function renderSummaryTable(summaries) {
        const summaryContainer = document.getElementById('summaryContainer');
        const summaryContent = document.getElementById('summaryContent');
        
        if (!summaryContainer || !summaryContent) return;
        
        let html = '';
        
        // Заголовки колонок
        const headers = ['Kogus', 'Allahindlus', 'Summa km-ta', '% KM', 'KM', 'Summa km-ga', 'Makstud sularaha', 'Makstud kaardiga', 'Kinkekaardid'];
        
        summaries.forEach(summary => {
            html += `<div class="summary-file">
                <div class="summary-file-name">📄 ${summary.fileName}</div>
                <table class="summary-table">
                    <thead>
                        <tr>
                            <th>Секция</th>
                            ${headers.map(h => `<th>${h}</th>`).join('')}
                        </tr>
                    </thead>
                    <tbody>`;
            
            summary.summaryRows.forEach(row => {
                html += `<tr>
                    <td class="section-name">${row.sectionName}</td>
                    ${row.values.map(v => `<td>${formatNumber(v)}</td>`).join('')}
                </tr>`;
            });
            
            html += `</tbody></table></div>`;
        });
        
        summaryContent.innerHTML = html;
        summaryContainer.style.display = 'block';
    }

    function formatNumber(num) {
        if (num === 0) return '';
        return num.toFixed(2).replace('.', ',');
    }

    function downloadFileFromBase64(base64Data, fileName) {
        const byteCharacters = atob(base64Data);
        const byteNumbers = new Array(byteCharacters.length);
        for (let i = 0; i < byteCharacters.length; i++) {
            byteNumbers[i] = byteCharacters.charCodeAt(i);
        }
        const byteArray = new Uint8Array(byteNumbers);
        const blob = new Blob([byteArray], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
        
        const url = window.URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = fileName;
        document.body.appendChild(a);
        a.click();
        window.URL.revokeObjectURL(url);
        document.body.removeChild(a);
    }

    function showMessage(text, type) {
        message.textContent = text;
        message.className = 'message visible ' + type;
    }

    function hideMessage() {
        message.classList.remove('visible');
    }

    function formatFileSize(bytes) {
        if (bytes === 0) return '0 Bytes';
        const k = 1024;
        const sizes = ['Bytes', 'KB', 'MB', 'GB'];
        const i = Math.floor(Math.log(bytes) / Math.log(k));
        return parseFloat((bytes / Math.pow(k, i)).toFixed(2)) + ' ' + sizes[i];
    }

    // Health check
    fetch('/api/excel/health')
        .then(response => response.json())
        .then(data => console.log('API Status:', data))
        .catch(error => {
            console.error('API not available:', error);
            showMessage('⚠️ Сервер недоступен. Попробуйте позже.', 'error');
        });
});
