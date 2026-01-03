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
                    files.push({
                        file: file,
                        value: '',
                        status: 'pending' // pending, processing, success, error
                    });
                }
            }
        }
        renderFilesList();
        updateDropZone();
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
        
        files.forEach((item, index) => {
            const div = document.createElement('div');
            div.className = 'file-item';
            div.innerHTML = `
                <span class="file-icon">📄</span>
                <div class="file-info">
                    <div class="file-name">${item.file.name}</div>
                    <div class="file-size">${formatFileSize(item.file.size)}</div>
                </div>
                <input type="number" 
                       class="file-value-input" 
                       step="0.01" 
                       placeholder="Значение"
                       value="${item.value}"
                       data-index="${index}">
                <span class="file-status" data-index="${index}">${getStatusIcon(item.status)}</span>
                <button type="button" class="file-remove" data-index="${index}">×</button>
            `;
            filesList.appendChild(div);
        });

        // Add event listeners
        document.querySelectorAll('.file-value-input').forEach(input => {
            input.addEventListener('change', (e) => {
                const index = parseInt(e.target.dataset.index);
                files[index].value = e.target.value;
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

    // Apply value to all files
    applyAllBtn.addEventListener('click', () => {
        const value = batchValue.value;
        if (value) {
            files.forEach((item, index) => {
                item.value = value;
            });
            renderFilesList();
        }
    });

    // Clear all files
    clearBtn.addEventListener('click', () => {
        files = [];
        renderFilesList();
        updateDropZone();
        hideMessage();
    });

    // Process all files
    processBtn.addEventListener('click', async () => {
        // Validate all files have values
        const missingValues = files.filter(f => !f.value);
        if (missingValues.length > 0) {
            showMessage(`❌ Укажите значения для всех файлов (${missingValues.length} без значения)`, 'error');
            return;
        }

        processBtn.disabled = true;
        loading.classList.add('visible');
        progressBar.classList.add('visible');
        hideMessage();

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
                formData.append('newValue', item.value);

                const response = await fetch('/api/excel/process', {
                    method: 'POST',
                    body: formData
                });

                if (response.ok) {
                    const blob = await response.blob();
                    downloadFile(blob, item.file.name);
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

        if (failed === 0) {
            showMessage(`✅ Успешно обработано ${successful} файлов!`, 'success');
        } else {
            showMessage(`⚠️ Обработано: ${successful} успешно, ${failed} с ошибками`, 'error');
        }
    });

    function downloadFile(blob, originalName) {
        const url = window.URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = originalName.replace(/\.xlsx?$/, '_processed$&');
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
