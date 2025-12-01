const fileInput = document.getElementById('file');
const goBtn = document.getElementById('go');
const status = document.getElementById('status');
const unmappedDiv = document.getElementById('unmapped');
const dropArea = document.getElementById('drop-area');
const downloadLinkDiv = document.getElementById('download-link');
const previewDiv = document.getElementById('preview');

function setStatus(text, busy=false){
  status.style.color = '';
  if (busy) {
    status.innerHTML = `<span class="spinner"></span>${text}`;
  } else {
    status.textContent = text;
  }
}

function showUnmapped(list){
  if (!list || list.length === 0){
    unmappedDiv.textContent = 'No unmapped categories.';
    unmappedDiv.style.background = '#f6fff6';
    unmappedDiv.style.color = '#0b662b';
    return;
  }
  const ul = document.createElement('ul');
  ul.style.margin = '0';
  ul.style.paddingLeft = '18px';
  list.forEach(it=>{
    const li = document.createElement('li');
    li.textContent = it;
    ul.appendChild(li);
  });
  unmappedDiv.innerHTML = '';
  unmappedDiv.appendChild(ul);
}

function showPreview(data){
  if (!data || data.length === 0) return;
  const table = document.createElement('table');
  table.className = 'preview-table';
  const thead = document.createElement('thead');
  const headerRow = document.createElement('tr');
  ['LIB_DETAIL', 'NBRE', '%', 'Upload Justificatif', 'Paiement en ligne', 'Action SI', 'Détail Action'].forEach(h=>{
    const th = document.createElement('th');
    th.textContent = h;
    headerRow.appendChild(th);
  });
  thead.appendChild(headerRow);
  table.appendChild(thead);
  const tbody = document.createElement('tbody');
  data.forEach(row=>{
    const tr = document.createElement('tr');
    ['LIB_DETAIL', 'NBRE', '%', 'Upload Justificatif', 'Paiement en ligne', 'Action SI', 'Détail Action'].forEach(col=>{
      const td = document.createElement('td');
      td.textContent = row[col] || '';
      tr.appendChild(td);
    });
    tbody.appendChild(tr);
  });
  table.appendChild(tbody);
  previewDiv.innerHTML = '<h3 style="margin:12px 0 6px">Preview</h3>';
  previewDiv.appendChild(table);
}

async function uploadAndGenerate(file){
  setStatus('Uploading...', true);
  goBtn.disabled = true;
  downloadLinkDiv.innerHTML = '';
  previewDiv.innerHTML = '';
  const form = new FormData();
  form.append('file', file);
  try {
    const res = await fetch('/generate-recap?as_json=1', { method: 'POST', body: form });
    if (!res.ok){
      const txt = await res.text();
      throw new Error(txt || res.statusText);
    }
    const json = await res.json();
    showUnmapped(json.unmapped || []);
    showPreview(json.preview || []);
    // download
    const b64 = json.file_base64;
    const byteChars = atob(b64);
    const byteNumbers = new Array(byteChars.length);
    for (let i = 0; i < byteChars.length; i++) byteNumbers[i] = byteChars.charCodeAt(i);
    const byteArray = new Uint8Array(byteNumbers);
    const blob = new Blob([byteArray], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const url = window.URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = json.filename || 'generated_recap.xlsx';
    a.textContent = 'Download generated_recap.xlsx';
    a.style.display = 'inline-block';
    a.style.marginRight = '8px';
    downloadLinkDiv.appendChild(a);
    // automatically click
    a.click();
    window.URL.revokeObjectURL(url);
    setStatus('Done — file downloaded.');
  } catch (err){
    console.error(err);
    setStatus('Error: ' + (err.message || err), false);
  } finally {
    goBtn.disabled = false;
  }
}

goBtn.addEventListener('click', async () => {
  const f = fileInput.files[0];
  if (!f) { alert('Please choose a file'); return; }
  await uploadAndGenerate(f);
});

['dragenter','dragover'].forEach(evt => {
  dropArea.addEventListener(evt, e=>{ e.preventDefault(); e.stopPropagation(); dropArea.classList.add('dragover'); });
});
['dragleave','drop'].forEach(evt => {
  dropArea.addEventListener(evt, e=>{ e.preventDefault(); e.stopPropagation(); dropArea.classList.remove('dragover'); });
});

dropArea.addEventListener('drop', e=>{
  const dt = e.dataTransfer;
  if (dt && dt.files && dt.files.length) {
    fileInput.files = dt.files;
    status.innerHTML = `✅ File uploaded successfully: <strong>${dt.files[0].name}</strong>`;
    status.style.color = '#0b662b';
  }
});

fileInput.addEventListener('change', () => {
  const f = fileInput.files[0];
  if (f) {
    status.innerHTML = `✅ File uploaded successfully: <strong>${f.name}</strong>`;
    status.style.color = '#0b662b';
  }
});

dropArea.addEventListener('click', (e)=> {
  if (e.target.tagName !== 'LABEL' && e.target.tagName !== 'INPUT') {
    fileInput.click();
  }
});

