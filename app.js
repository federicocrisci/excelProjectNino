/* Interfaccia del convertitore locale. */
(function () {
  'use strict';

  const ids = [
    'uploadCard', 'fileInput', 'dropzone', 'selectedFile', 'fileName', 'fileSize',
    'replaceFile', 'progress', 'errorBox', 'errorText', 'reviewSection', 'reviewTitle',
    'sourceSheets', 'sourceRows', 'sourceCells', 'giftRows', 'warningsBox',
    'warningsCount', 'warningsText', 'copyWarnings', 'copyStatus', 'downloadButton',
    'downloadSuccess', 'liveStatus', 'stepUpload', 'stepReview', 'stepDownload',
  ];
  const el = Object.fromEntries(ids.map(id => [id, document.getElementById(id)]));
  const countFormat = new Intl.NumberFormat('it-IT');
  const sizeFormat = new Intl.NumberFormat('it-IT', { maximumFractionDigits: 1 });
  let result = null;
  let processing = false;

  function setStatus(message) {
    el.liveStatus.textContent = message;
  }

  function setStep(step) {
    const steps = [el.stepUpload, el.stepReview, el.stepDownload];
    steps.forEach((item, index) => {
      item.classList.toggle('active', index === step);
      item.classList.toggle('complete', index < step);
      if (index === step) item.setAttribute('aria-current', 'step');
      else item.removeAttribute('aria-current');
    });
  }

  function setBusy(busy) {
    processing = busy;
    el.uploadCard.setAttribute('aria-busy', String(busy));
    el.progress.hidden = !busy;
    el.dropzone.disabled = busy;
    el.fileInput.disabled = busy;
    el.replaceFile.disabled = busy;
    el.downloadButton.disabled = busy || !result;
  }

  function showError(message) {
    el.errorText.textContent = message;
    el.errorBox.hidden = false;
  }

  function pickFile() {
    if (!processing) el.fileInput.click();
  }

  function renderResult(conversion) {
    for (const name of ['sourceSheets', 'sourceRows', 'sourceCells', 'giftRows']) {
      el[name].textContent = countFormat.format(conversion.stats[name]);
    }
    const count = conversion.anomalies.length;
    el.warningsBox.hidden = count === 0;
    el.warningsBox.open = false;
    el.warningsText.value = conversion.anomalies.join('\n');
    el.warningsCount.textContent = countFormat.format(count);
    el.copyStatus.textContent = '';
    el.reviewSection.hidden = false;
    result = conversion;
    setStep(1);
    setStatus('New.xlsx è pronto per il download.');
  }

  async function readFile(file) {
    if (!file || processing) return;

    result = null;
    el.downloadButton.disabled = true;
    el.reviewSection.hidden = true;
    el.errorBox.hidden = true;
    el.downloadSuccess.hidden = true;
    setStep(0);

    el.fileName.textContent = file.name;
    const mebibyte = 1024 * 1024;
    el.fileSize.textContent = file.size >= mebibyte
      ? `${sizeFormat.format(file.size / mebibyte)} MB`
      : `${sizeFormat.format(file.size / 1024)} KB`;
    el.selectedFile.hidden = false;
    el.dropzone.hidden = true;
    if (!/\.xlsx$/i.test(file.name)) {
      showError('Scegli il Canvas originale in formato .xlsx.');
      el.replaceFile.focus();
      return;
    }

    setBusy(true);
    setStatus('Conversione del Canvas in corso.');
    try {
      if (typeof window.CanvasConverter?.convert !== 'function') {
        throw new Error('Il convertitore non è disponibile. Estrai lo ZIP e apri il file New.html.');
      }
      const bytes = await file.arrayBuffer();
      // Consente al browser di mostrare lo stato prima della conversione sincrona.
      await new Promise(resolve => setTimeout(resolve, 50));
      renderResult(window.CanvasConverter.convert(bytes));
    } catch (error) {
      showError(error?.message ?? String(error));
    } finally {
      setBusy(false);
    }
    if (result) el.reviewTitle.focus();
    else el.replaceFile.focus();
  }

  function download() {
    if (!result || processing) return;
    const blob = new Blob([result.bytes], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = 'New.xlsx';
    document.body.append(link);
    link.click();
    link.remove();
    setTimeout(() => URL.revokeObjectURL(url), 60_000);
    setStep(2);
    el.downloadSuccess.hidden = false;
  }

  async function copyWarnings() {
    try {
      await navigator.clipboard.writeText(el.warningsText.value);
      el.copyStatus.textContent = 'Segnalazioni copiate negli appunti.';
    } catch {
      el.warningsText.focus();
      el.warningsText.select();
      el.copyStatus.textContent = 'Premi Ctrl+C o Comando+C per copiare il testo selezionato.';
    }
  }

  el.dropzone.addEventListener('click', pickFile);
  el.replaceFile.addEventListener('click', pickFile);
  el.fileInput.addEventListener('change', event => {
    readFile(event.target.files[0]);
    event.target.value = '';
  });
  el.uploadCard.addEventListener('dragover', event => {
    if (!Array.from(event.dataTransfer.types).includes('Files')) return;
    event.preventDefault();
    if (processing) return;
    event.dataTransfer.dropEffect = 'copy';
    el.uploadCard.classList.add('dragging');
  });
  el.uploadCard.addEventListener('dragleave', event => {
    if (!el.uploadCard.contains(event.relatedTarget)) el.uploadCard.classList.remove('dragging');
  });
  el.uploadCard.addEventListener('drop', event => {
    event.preventDefault();
    el.uploadCard.classList.remove('dragging');
    if (processing) return;
    const files = event.dataTransfer.files;
    if (files.length > 1) showError('Carica un solo Canvas alla volta.');
    else readFile(files[0]);
  });
  for (const type of ['dragover', 'drop']) {
    document.addEventListener(type, event => {
      if (Array.from(event.dataTransfer.types).includes('Files')) event.preventDefault();
    });
  }
  el.downloadButton.addEventListener('click', download);
  el.copyWarnings.addEventListener('click', copyWarnings);
})();
