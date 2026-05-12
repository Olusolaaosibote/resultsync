// ResultSync — Frontend JS

function triggerPick(inputId) {
  document.getElementById(inputId).click();
}

function fileSelected(input, statusId, zoneId) {
  const status = document.getElementById(statusId);
  const zone   = document.getElementById(zoneId);

  if (input.files && input.files[0]) {
    const file  = input.files[0];
    const fname = file.name.toLowerCase();
    const isRaw = input.id === 'raw_file';

    // Raw sheet: xlsx, docx, pdf  |  Portal template: xlsx only
    const valid = isRaw
      ? (fname.endsWith('.xlsx') || fname.endsWith('.docx') || fname.endsWith('.pdf'))
      : fname.endsWith('.xlsx');

    if (!valid) {
      status.textContent = isRaw
        ? '✘ Accepted: Excel (.xlsx), Word (.docx), PDF (.pdf)'
        : '✘ Portal template must be .xlsx';
      zone.classList.remove('selected');
      zone.classList.add('error');
      input.value = '';
      checkBothSelected();
      return;
    }

    const sizeMB = (file.size / (1024 * 1024)).toFixed(2);
    status.textContent = `✔ ${file.name} (${sizeMB} MB)`;
    zone.classList.add('selected');
    zone.classList.remove('error');
  } else {
    status.textContent = 'Click or drag file here';
    zone.classList.remove('selected');
  }
  checkBothSelected();
}

function checkBothSelected() {
  const rawFile    = document.getElementById('raw_file');
  const portalFile = document.getElementById('portal_file');
  const btn        = document.getElementById('process-btn');
  if (!btn) return;
  const bothSelected = rawFile    && rawFile.files    && rawFile.files.length > 0 &&
                       portalFile && portalFile.files && portalFile.files.length > 0;
  btn.disabled = !bothSelected;
}

// Loading states on submit
document.addEventListener('DOMContentLoaded', () => {
  const form = document.getElementById('upload-form');
  if (form) {
    form.addEventListener('submit', () => {
      const btn = document.getElementById('process-btn');
      if (btn) {
        btn.disabled = true;
        btn.innerHTML = '<span class="btn-icon">⏳</span> Processing...';
      }
    });
  }

  const transferForm = document.getElementById('transfer-form');
  if (transferForm) {
    transferForm.addEventListener('submit', () => {
      const btn = document.getElementById('transfer-btn');
      if (btn) {
        btn.disabled = true;
        btn.innerHTML = '<span class="btn-icon">⏳</span> Transferring...';
      }
    });
  }
});
