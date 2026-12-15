const dropZone = document.querySelector('#dropZone');
const fileInput = document.querySelector('#fileInput');
const browseButton = document.querySelector('#browseButton');
const filePanel = document.querySelector('#filePanel');
const fileList = document.querySelector('#fileList');
const clearButton = document.querySelector('#clearButton');
const reverseButton = document.querySelector('#reverseButton');
const mergeButton = document.querySelector('#mergeButton');
const mergeProgress = document.querySelector('#mergeProgress');
const statusText = document.querySelector('#status');
const modeButtons = document.querySelectorAll('.mode-button');
const formatNote = document.querySelector('#formatNote');
const fileHint = document.querySelector('#fileHint');
const fileHelper = document.querySelector('#fileHelper');
const mergeLabel = document.querySelector('#mergeLabel');
const outputNote = document.querySelector('#outputNote');
const dedupeOption = document.querySelector('#dedupeOption');
const deduplicateInput = document.querySelector('#deduplicate');

let selectedFiles = [];
let draggedIndex = null;
let mergeMode = 'powerpoint';

const modeDetails = {
    powerpoint: {
        accept: '.ppt,.pptx',
        extensions: /\.(ppt|pptx)$/i,
        note: 'PPT + PPTX',
        hint: 'PowerPoint 97–2003 and modern PowerPoint files',
        helper: 'Drag the handles to set the slide deck order.',
        label: 'Merge presentations',
        output: 'Output: merged.pptx',
    },
    pdf: {
        accept: '.pdf',
        extensions: /\.pdf$/i,
        note: 'PDF',
        hint: 'Portable Document Format files',
        helper: 'Drag the handles to set the PDF page order.',
        label: 'Merge PDFs',
        output: 'Output: merged.pdf',
    },
};

function setStatus(message, isError = false) {
    statusText.textContent = message;
    statusText.classList.toggle('error', isError);
}

function addFiles(fileListToAdd) {
    const details = modeDetails[mergeMode];
    const supportedFiles = [...fileListToAdd].filter((file) => details.extensions.test(file.name));
    const existingNames = new Set(selectedFiles.map((file) => `${file.name}-${file.size}`));
    const newFiles = supportedFiles.filter((file) => !existingNames.has(`${file.name}-${file.size}`));
    selectedFiles = [...selectedFiles, ...newFiles];
    renderFiles();

    if (supportedFiles.length !== fileListToAdd.length) {
        setStatus(`Only ${mergeMode === 'pdf' ? '.pdf' : '.ppt and .pptx'} files can be added in this mode.`, true);
    } else {
        setStatus('');
    }
}

function renderFiles() {
    filePanel.hidden = selectedFiles.length === 0;
    fileList.innerHTML = '';

    selectedFiles.forEach((file, index) => {
        const item = document.createElement('li');
        item.className = 'file-item';
        item.draggable = true;
        item.dataset.index = index;
        const number = document.createElement('span');
        number.className = 'file-number';
        number.textContent = String(index + 1).padStart(2, '0');
        const name = document.createElement('span');
        name.className = 'file-name';
        name.textContent = file.name;
        name.title = file.name;
        const removeButton = document.createElement('button');
        removeButton.className = 'remove-button';
        removeButton.type = 'button';
        removeButton.setAttribute('aria-label', `Remove ${file.name}`);
        removeButton.textContent = '×';
        item.append(number, name, removeButton);

        item.addEventListener('dragstart', () => {
            draggedIndex = index;
            item.classList.add('is-dragging');
        });
        item.addEventListener('dragend', () => item.classList.remove('is-dragging'));
        item.addEventListener('dragover', (event) => event.preventDefault());
        item.addEventListener('drop', (event) => {
            event.preventDefault();
            if (draggedIndex === null || draggedIndex === index) return;
            const [movedFile] = selectedFiles.splice(draggedIndex, 1);
            selectedFiles.splice(index, 0, movedFile);
            draggedIndex = null;
            renderFiles();
        });
        removeButton.addEventListener('click', () => {
            selectedFiles.splice(index, 1);
            renderFiles();
        });
        fileList.appendChild(item);
    });
}

dropZone.addEventListener('click', (event) => {
    if (event.target !== browseButton) fileInput.click();
});
browseButton.addEventListener('click', () => fileInput.click());
dropZone.addEventListener('keydown', (event) => {
    if (event.key === 'Enter' || event.key === ' ') fileInput.click();
});
fileInput.addEventListener('change', (event) => addFiles(event.target.files));

['dragenter', 'dragover'].forEach((eventName) => {
    dropZone.addEventListener(eventName, (event) => {
        event.preventDefault();
        dropZone.classList.add('is-dragging');
    });
});
['dragleave', 'drop'].forEach((eventName) => {
    dropZone.addEventListener(eventName, (event) => {
        event.preventDefault();
        dropZone.classList.remove('is-dragging');
    });
});
dropZone.addEventListener('drop', (event) => addFiles(event.dataTransfer.files));
clearButton.addEventListener('click', () => {
    selectedFiles = [];
    fileInput.value = '';
    renderFiles();
    setStatus('');
});

reverseButton.addEventListener('click', () => {
    if (selectedFiles.length < 2) {
        setStatus('Add at least two files to reverse the order.', true);
        return;
    }

    selectedFiles.reverse();
    renderFiles();
    setStatus(`Order reversed: ${selectedFiles.length} files, from last to first.`);
});

modeButtons.forEach((button) => {
    button.addEventListener('click', () => {
        const nextMode = button.dataset.mode;
        if (nextMode === mergeMode) return;
        mergeMode = nextMode;
        selectedFiles = [];
        fileInput.value = '';
        const details = modeDetails[mergeMode];
        fileInput.accept = details.accept;
        modeButtons.forEach((modeButton) => {
            const isActive = modeButton.dataset.mode === mergeMode;
            modeButton.classList.toggle('is-active', isActive);
            modeButton.setAttribute('aria-selected', isActive);
        });
        formatNote.textContent = details.note;
        fileHint.textContent = details.hint;
        fileHelper.textContent = details.helper;
        mergeLabel.textContent = details.label;
        outputNote.textContent = details.output;
        dedupeOption.hidden = mergeMode !== 'powerpoint';
        deduplicateInput.checked = false;
        dropZone.setAttribute('aria-label', `Choose ${mergeMode === 'pdf' ? 'PDF' : 'PowerPoint'} files`);
        renderFiles();
        setStatus('');
    });
});

mergeButton.addEventListener('click', async () => {
    if (!selectedFiles.length) return;
    const formData = new FormData();
    formData.append('type', mergeMode);
    formData.append('deduplicate', deduplicateInput.checked ? 'true' : 'false');
    selectedFiles.forEach((file) => formData.append('files', file, file.name));
    mergeButton.disabled = true;
    mergeProgress.hidden = false;
    setStatus(mergeMode === 'pdf' ? 'Uploading and merging PDFs...' : 'Uploading and merging presentations...');

    try {
        const response = await fetch('/merge', { method: 'POST', body: formData });
        if (!response.ok) {
            const result = await response.json();
            throw new Error(result.error || 'The merge failed.');
        }
        const blob = await response.blob();
        const downloadUrl = URL.createObjectURL(blob);
        const link = document.createElement('a');
        link.href = downloadUrl;
        link.download = mergeMode === 'pdf' ? 'merged.pdf' : 'merged.pptx';
        link.click();
        URL.revokeObjectURL(downloadUrl);
        const outputType = mergeMode === 'pdf' ? 'PDF' : 'presentation';
        const skippedCount = Number(response.headers.get('X-SlideJoin-Skipped-Count') || 0);
        const skippedHeader = response.headers.get('X-SlideJoin-Skipped-Slides') || '';
        if (skippedCount > 0) {
            const skippedSlides = skippedHeader.split(',').filter(Boolean).map((entry) => {
                const [fileNumber, slideNumber] = entry.split(':').map(Number);
                const file = selectedFiles[fileNumber - 1];
                return `${file?.name || `File ${fileNumber}`}, slide ${slideNumber}`;
            });
            const unlistedCount = skippedCount - skippedSlides.length;
            const listed = skippedSlides.length ? `: ${skippedSlides.join('; ')}` : '';
            const more = unlistedCount > 0 ? `; ${unlistedCount} more not listed` : '';
            setStatus(`Done. Your merged ${outputType} is downloading. Skipped ${skippedCount} likely duplicate slides${listed}${more}.`);
        } else {
            setStatus(`Done. Your merged ${outputType} is downloading.`);
        }
    } catch (error) {
        setStatus(error.message, true);
    } finally {
        mergeButton.disabled = false;
        mergeProgress.hidden = true;
    }
});
