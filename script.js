// State Management
const AppState = {
  step: 1,
  file1: { file: null, headers: [], data: [], prefix: "Base" },
  file2: { file: null, headers: [], data: [], prefix: "Sec" },
  joinKey: {
    col1: "",
    col2: "",
    transforms: { trim: true, lower: true, upper: false, rmZero: true, rmDot: true, rmPrefix: "zcrm_", regex: "", replace: "" }
  },
  fields: [], // { id, finalName, sourceSheet, sourceCol, advOpen, transforms: {...} }
  processedData: [],
  matches: 0
};

// Elements
const btnNext = document.getElementById('btn-next');
const btnPrev = document.getElementById('btn-prev');
const btnExport = document.getElementById('btn-export');
const stepTitle = document.getElementById('step-title');
const stepDesc = document.getElementById('step-desc');
const stepTitles = {
  1: { t: "Importação de Arquivos", d: "Selecione as planilhas que deseja unificar." },
  2: { t: "Chave de Ligação", d: "Escolha qual identificador único vai ligar os registros das duas planilhas." },
  3: { t: "Mapeamento e Regras", d: "Defina quais colunas estarão na planilha final. Mostramos apenas o essencial, mas você pode aplicar regras de limpeza avançadas em cada campo se precisar." },
  4: { t: "Preview e Exportação", d: "Verifique os dados resultantes antes de exportar o Excel final." }
};

// Loading Overlay Actions
const loadingOverlay = document.getElementById('loading-overlay');
const loadingText = document.getElementById('loading-text');

function showLoading(text) {
  if (loadingText) loadingText.textContent = text;
  if (loadingOverlay) loadingOverlay.classList.remove('hidden');
}
function hideLoading() {
  if (loadingOverlay) loadingOverlay.classList.add('hidden');
}

// Toast Notification
function showToast(message, type = 'success') {
  const container = document.getElementById('toast-container');
  const template = document.getElementById('toast-template');
  const clone = template.content.cloneNode(true);
  const toast = clone.querySelector('.toast');
  
  toast.classList.add(type);
  toast.querySelector('.message').textContent = message;
  toast.querySelector('.icon').className = type === 'success' ? 'ph-fill ph-check-circle' : 'ph-fill ph-warning-circle';
  
  container.appendChild(toast);
  setTimeout(() => {
    toast.style.opacity = '0';
    setTimeout(() => toast.remove(), 300);
  }, 3000);
}

// Utilitário para evitar que caracteres especiais quebrem a tela
function escapeHTML(str) {
  return String(str || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#039;");
}

// Step Navigation
function updateNavigation() {
  document.querySelectorAll('.view-section').forEach(el => {
    el.classList.add('hidden');
    el.classList.remove('active');
  });
  
  const currentView = document.getElementById(`view-step-${AppState.step}`);
  if (currentView) {
    currentView.classList.remove('hidden');
    currentView.classList.add('active');
  }
  
  document.querySelectorAll('.step-btn').forEach((btn, idx) => {
    const s = idx + 1;
    if(s === AppState.step) btn.classList.add('active');
    else btn.classList.remove('active');
    if(s < AppState.step) btn.removeAttribute('disabled');
  });

  stepTitle.textContent = stepTitles[AppState.step].t;
  stepDesc.textContent = stepTitles[AppState.step].d;

  btnPrev.classList.toggle('hidden', AppState.step === 1);
  
  if (AppState.step === 4) {
    btnNext.classList.add('hidden');
    btnExport.classList.remove('hidden');
    processAndPreview();
  } else {
    btnNext.classList.remove('hidden');
    btnExport.classList.add('hidden');
    validateStep();
  }
}

function validateStep() {
  let valid = false;
  if (AppState.step === 1) valid = AppState.file1.file && AppState.file2.file;
  if (AppState.step === 2) valid = AppState.joinKey.col1 && AppState.joinKey.col2;
  if (AppState.step === 3) valid = true; // optional
  btnNext.disabled = !valid;
}

btnNext.addEventListener('click', async () => {
  try {
    if (AppState.step === 1) {
      btnNext.disabled = true;
      showLoading("Lendo planilhas e extraindo colunas...");
      await new Promise(r => setTimeout(r, 50)); // Permite a tela de loading renderizar

      await loadExcelFiles();
      setupJoinKeyStep();
      hideLoading();
    } else if (AppState.step === 2) {
      generateAutoFields();
    }
    
    AppState.step++;
    updateNavigation();
    btnNext.disabled = false;
  } catch (err) {
    console.error(err);
    hideLoading();
    btnNext.disabled = false;
  }
});

btnPrev.addEventListener('click', () => {
  AppState.step--;
  updateNavigation();
});

// === STEP 1: FILE UPLOAD ===
function setupDropzone(zoneId, inputId, infoId, stateKey) {
  const zone = document.getElementById(zoneId);
  const input = document.getElementById(inputId);
  const info = document.getElementById(infoId);
  const nameSpan = info.querySelector('.filename');

  zone.addEventListener('click', () => input.click());
  zone.addEventListener('dragover', e => { e.preventDefault(); zone.classList.add('dragover'); });
  zone.addEventListener('dragleave', () => zone.classList.remove('dragover'));
  zone.addEventListener('drop', e => {
    e.preventDefault();
    zone.classList.remove('dragover');
    if (e.dataTransfer.files.length) handleFile(e.dataTransfer.files[0]);
  });
  input.addEventListener('change', e => {
    if (e.target.files.length) handleFile(e.target.files[0]);
  });

  function handleFile(file) {
    AppState[stateKey].file = file;
    zone.style.display = 'none';
    info.classList.remove('hidden');
    nameSpan.textContent = file.name;
    showToast(`${file.name} carregado com sucesso.`);
    validateStep();
  }
}

setupDropzone('dropzone-1', 'file-1', 'file-info-1', 'file1');
setupDropzone('dropzone-2', 'file-2', 'file-info-2', 'file2');

// Excel Reader (Reutilizando motor robusto do SheetJS)
async function readExcelAsJSON(file) {
  const data = await file.arrayBuffer();
  const workbook = XLSX.read(data, { type: 'array' });
  for (const name of workbook.SheetNames) {
    const sheet = workbook.Sheets[name];
    const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "", raw: false });
    const hIndex = rows.findIndex(r => r.filter(c => String(c || "").trim() !== "").length > 0);
    if (hIndex === -1) continue;
    const headers = rows[hIndex].map((h, i) => {
      const val = String(h || "").trim();
      return val === "" ? `Coluna_${i + 1}` : val;
    });
    const dataset = rows.slice(hIndex + 1).map(row => {
      const obj = {};
      headers.forEach((h, i) => { obj[h] = row[i] ?? ""; });
      return obj;
    });
    if (headers.length > 0) return { headers, data: dataset };
  }
  throw new Error("Não foi possível encontrar uma tabela válida na planilha.");
}

async function loadExcelFiles() {
  try {
    const r1 = await readExcelAsJSON(AppState.file1.file);
    AppState.file1.headers = r1.headers;
    AppState.file1.data = r1.data;
    
    const r2 = await readExcelAsJSON(AppState.file2.file);
    AppState.file2.headers = r2.headers;
    AppState.file2.data = r2.data;
  } catch (err) {
    showToast(err.message, 'error');
    throw err;
  }
}

// === STEP 2: JOIN KEY SELECTION ===
function setupJoinKeyStep() {
  const norm = str => String(str||"").toLowerCase().replace(/[^a-z0-9]/g,'');
  const select1 = document.getElementById('join-key-1');
  const select2 = document.getElementById('join-key-2');

  // Tenta achar colunas que tem "ID" no nome
  const f1Guessed = AppState.file1.headers.find(x => norm(x).includes('id')) || AppState.file1.headers[0];
  const f2Guessed = AppState.file2.headers.find(x => norm(x).includes('id') || norm(x).includes('identificador')) || AppState.file2.headers[0];
  
  AppState.joinKey.col1 = f1Guessed;
  AppState.joinKey.col2 = f2Guessed;

  select1.innerHTML = buildOptions(AppState.file1.headers, f1Guessed);
  select2.innerHTML = buildOptions(AppState.file2.headers, f2Guessed);

  select1.onchange = e => { AppState.joinKey.col1 = e.target.value; validateStep(); };
  select2.onchange = e => { AppState.joinKey.col2 = e.target.value; validateStep(); };
}

function buildOptions(headers, selected) {
  let opts = `<option value="">-- Nenhuma --</option>`;
  headers.forEach(h => {
    const escapedH = escapeHTML(h);
    opts += `<option value="${escapedH}" ${h === selected ? 'selected':''}>${escapeHTML(h)}</option>`;
  });
  return opts;
}

// === STEP 3: FIELD BUILDER ===
function generateAutoFields() {
  if (AppState.fields.length > 0) return; // Não recria se o usuário já voltou para editar algo
  
  let idx = 0;
  const baseTfs = () => ({ trim: true, lower: false, upper: false, rmZero: false, rmDot: false, rmPrefix: "", regex: "", replace: "" });
  
  AppState.file1.headers.forEach(h => {
    AppState.fields.push({ id: idx++, finalName: h, sourceSheet: 1, sourceCol: h, advOpen: false, transforms: baseTfs() });
  });

  AppState.file2.headers.forEach(h => {
    if (h === AppState.joinKey.col2) return; // ignora duplicar a chave
    const exists = AppState.fields.some(f => f.finalName.toLowerCase() === h.toLowerCase());
    const finalH = exists ? `Integração - ${h}` : h;
    AppState.fields.push({ id: idx++, finalName: finalH, sourceSheet: 2, sourceCol: h, advOpen: false, transforms: baseTfs() });
  });

  renderFields();
}

function renderFields() {
  const container = document.getElementById('fields-container');
  container.innerHTML = '';

  AppState.fields.forEach(f => {
    const div = document.createElement('div');
    div.className = 'field-card';
    div.dataset.id = f.id;
    
    const opt1 = AppState.file1.headers.map(h => `<option value="${escapeHTML(h)}" ${f.sourceSheet===1&&f.sourceCol===h?'selected':''}>${escapeHTML(h)}</option>`).join('');
    const opt2 = AppState.file2.headers.map(h => `<option value="${escapeHTML(h)}" ${f.sourceSheet===2&&f.sourceCol===h?'selected':''}>${escapeHTML(h)}</option>`).join('');

    div.innerHTML = `
      <div class="field-row">
        <div class="field-col name-col">
          <label>Nome Final na Planilha</label>
          <input type="text" class="form-control f-name" value="${escapeHTML(f.finalName)}">
        </div>
        <div class="field-col source-col">
          <label>Origem do Dado</label>
          <div class="source-boxes">
            <label class="source-box ${f.sourceSheet===1?'active':''}">
              <div class="sb-head">
                <input type="radio" name="src_${f.id}" value="1" ${f.sourceSheet===1?'checked':''}>
                <span class="badge badge-s1">Planilha 1</span>
              </div>
              <select class="form-control sel-src1" ${f.sourceSheet!==1?'disabled':''}>
                <option value="">-- Nenhuma --</option>${opt1}
              </select>
            </label>
            <label class="source-box ${f.sourceSheet===2?'active':''}">
              <div class="sb-head">
                <input type="radio" name="src_${f.id}" value="2" ${f.sourceSheet===2?'checked':''}>
                <span class="badge badge-s2">Planilha 2</span>
              </div>
              <select class="form-control sel-src2" ${f.sourceSheet!==2?'disabled':''}>
                <option value="">-- Nenhuma --</option>${opt2}
              </select>
            </label>
          </div>
        </div>
        <div class="field-actions">
          <button class="btn-icon btn-adv" title="Regras e Tratativas"><i class="ph ph-gear"></i> Avançado</button>
          <button class="btn-icon btn-del" title="Remover Campo"><i class="ph ph-trash"></i></button>
        </div>
      </div>
      <div class="field-advanced ${f.advOpen ? '':'hidden'}">
         <div class="adv-grid">
            <div>
              <label style="display:block; margin-bottom:8px; font-weight:600; color:var(--text-main)">Limpeza Rápida</label>
              <div class="chk-group">
                <label class="check-label"><input type="checkbox" data-tf="trim" ${f.transforms.trim?'checked':''}> Remover Espaços Soltos (Trim)</label>
                <label class="check-label"><input type="checkbox" data-tf="lower" ${f.transforms.lower?'checked':''}> Tudo minúsculo</label>
                <label class="check-label"><input type="checkbox" data-tf="upper" ${f.transforms.upper?'checked':''}> Tudo MAIÚSCULO</label>
                <label class="check-label"><input type="checkbox" data-tf="rmZero" ${f.transforms.rmZero?'checked':''}> Apagar Zeros à Esquerda (ex: 0012 -> 12)</label>
                <label class="check-label"><input type="checkbox" data-tf="rmDot" ${f.transforms.rmDot?'checked':''}> Apagar casa ".0" invisível</label>
              </div>
            </div>
            <div>
              <label style="display:block; margin-bottom:8px; font-weight:600; color:var(--text-main)">Substituições (Regex / String)</label>
              <input type="text" class="form-control mb-2 t-prefix" placeholder="Apagar Prefixo (ex: zcrm_)" value="${escapeHTML(f.transforms.rmPrefix)}">
              <div style="display:flex; gap:8px;">
                <input type="text" class="form-control t-rgx" placeholder="Localizar e Apagar..." value="${escapeHTML(f.transforms.regex)}">
                <input type="text" class="form-control t-rep" placeholder="Substituir por..." value="${escapeHTML(f.transforms.replace)}">
              </div>
            </div>
         </div>
      </div>
    `;
    container.appendChild(div);
  });
}

// Event Delegation para o Field Builder não perder foco ao digitar
document.getElementById('fields-container').addEventListener('change', e => {
  const card = e.target.closest('.field-card');
  if(!card) return;
  const f = AppState.fields.find(x => x.id == card.dataset.id);
  
  if(e.target.type === 'radio') {
    f.sourceSheet = parseInt(e.target.value);
    card.querySelectorAll('.source-box').forEach(el => el.classList.remove('active'));
    e.target.closest('.source-box').classList.add('active');
    card.querySelector('.sel-src1').disabled = (f.sourceSheet !== 1);
    card.querySelector('.sel-src2').disabled = (f.sourceSheet !== 2);
  }
  if(e.target.classList.contains('sel-src1')) f.sourceCol = e.target.value;
  if(e.target.classList.contains('sel-src2')) f.sourceCol = e.target.value;
  if(e.target.dataset.tf) f.transforms[e.target.dataset.tf] = e.target.checked;
});

document.getElementById('fields-container').addEventListener('input', e => {
  const card = e.target.closest('.field-card');
  if(!card) return;
  const f = AppState.fields.find(x => x.id == card.dataset.id);
  if(e.target.classList.contains('f-name')) f.finalName = e.target.value;
  if(e.target.classList.contains('t-prefix')) f.transforms.rmPrefix = e.target.value;
  if(e.target.classList.contains('t-rgx')) f.transforms.regex = e.target.value;
  if(e.target.classList.contains('t-rep')) f.transforms.replace = e.target.value;
});

document.getElementById('fields-container').addEventListener('click', e => {
  const btnAdv = e.target.closest('.btn-adv');
  if(btnAdv) {
    const f = AppState.fields.find(x => x.id == btnAdv.closest('.field-card').dataset.id);
    f.advOpen = !f.advOpen;
    btnAdv.closest('.field-card').querySelector('.field-advanced').classList.toggle('hidden');
  }
  const btnDel = e.target.closest('.btn-del');
  if(btnDel) {
    const id = btnDel.closest('.field-card').dataset.id;
    AppState.fields = AppState.fields.filter(x => x.id != id);
    btnDel.closest('.field-card').remove();
  }
});

document.getElementById('btn-add-field').addEventListener('click', () => {
  AppState.fields.push({ 
    id: Date.now(), finalName: "Novo Campo", sourceSheet: 1, sourceCol: "", advOpen: false, 
    transforms: { trim: true, lower: false, upper: false, rmZero: false, rmDot: false, rmPrefix: "", regex: "", replace: "" } 
  });
  renderFields();
  setTimeout(() => document.querySelector('.content-scroll').scrollTo(0, document.querySelector('.content-scroll').scrollHeight), 100);
});

function applyTransforms(value, rules) {
  if (value === null || value === undefined) return "";
  let v = String(value);
  if (rules.trim) v = v.trim();
  if (rules.lower) v = v.toLowerCase();
  if (rules.upper) v = v.toUpperCase();
  if (rules.rmPrefix && v.startsWith(rules.rmPrefix)) v = v.substring(rules.rmPrefix.length);
  if (rules.rmDot) v = v.replace(/\.0$/, "");
  if (rules.rmZero) v = v.replace(/^0+/, "");
  if (rules.regex) {
    try { v = v.replace(new RegExp(rules.regex, 'g'), rules.replace || ""); } catch(e) { console.error("Regex inválida"); }
  }
  return v;
}

// === STEP 4: PROCESSING & PREVIEW ===
function processAndPreview() {
  const f2Lookup = new Map();

  // Hash File 2
  AppState.file2.data.forEach(row => {
    let keyVal = applyTransforms(row[AppState.joinKey.col2], AppState.joinKey.transforms);
    if (keyVal) {
      if (!f2Lookup.has(keyVal)) f2Lookup.set(keyVal, []);
      f2Lookup.get(keyVal).push(row);
    }
  });

  AppState.processedData = [];
  AppState.matches = 0;

  // Iterate File 1 and Merge
  AppState.file1.data.forEach(row1 => {
    let keyVal = applyTransforms(row1[AppState.joinKey.col1], AppState.joinKey.transforms);
    
    let matchingRows2 = f2Lookup.get(keyVal) || [{}]; // fallback to empty object if no match
    if (f2Lookup.has(keyVal)) AppState.matches++;

    matchingRows2.forEach(row2 => {
      const finalRow = {};
      AppState.fields.forEach(f => {
        let val = "";
        if (f.sourceSheet === 1 && f.sourceCol) val = row1[f.sourceCol] ?? "";
        else if (f.sourceSheet === 2 && f.sourceCol) val = row2[f.sourceCol] ?? "";
        
        finalRow[f.finalName] = applyTransforms(val, f.transforms);
      });
      AppState.processedData.push(finalRow);
    });
  });

  renderPreviewTable(AppState.fields, AppState.processedData.slice(0, 50));
  document.getElementById('match-badge').textContent = `${AppState.matches} associações encontradas`;
}

function renderPreviewTable(columns, dataRows) {
  const thead = document.getElementById('preview-thead');
  const tbody = document.getElementById('preview-tbody');
  
  thead.innerHTML = `<tr>${columns.map(c => `<th>${escapeHTML(c.finalName)}</th>`).join('')}</tr>`;
  
  tbody.innerHTML = dataRows.map(row => `
    <tr>
      ${columns.map(c => `<td>${escapeHTML(row[c.finalName] || '')}</td>`).join('')}
    </tr>
  `).join('');
}

// === EXPORT ===
btnExport.addEventListener('click', () => {
  showLoading("Unificando e gerando arquivo Excel final...");
  setTimeout(() => {
    try {
      const wb = XLSX.utils.book_new();
      const ws = XLSX.utils.json_to_sheet(AppState.processedData);
      XLSX.utils.book_append_sheet(wb, ws, "Unificado");
      
      const dt = new Date();
      const fileName = `Export_Unificado_${dt.getFullYear()}${(dt.getMonth()+1).toString().padStart(2,'0')}${dt.getDate().toString().padStart(2,'0')}.xlsx`;
      
      XLSX.writeFile(wb, fileName);
      showToast("Download iniciado!");
    } catch (e) {
      showToast("Erro ao exportar", "error");
    } finally {
      hideLoading();
    }
  }, 100);
});