/* ─── State ────────────────────────────────────────────── */
let records = [];

/* ─── DOM refs ─────────────────────────────────────────── */
const uploadScreen   = document.getElementById('uploadScreen');
const appShell       = document.getElementById('appShell');
const uploadZone     = document.getElementById('uploadZone');
const fileInput      = document.getElementById('fileInput');
const browseBtn      = document.getElementById('browseBtn');
const changeFileBtn  = document.getElementById('changeFileBtn');

// Top bar pill
const fileStatusPill = document.getElementById('fileStatusPill');
const pillDot        = document.getElementById('pillDot');
const pillText       = document.getElementById('pillText');
const pillCount      = document.getElementById('pillCount');

// Search
const searchPanel    = document.getElementById('searchPanel');
const searchInput    = document.getElementById('searchInput');
const clearBtn       = document.getElementById('clearBtn');
const searchTips     = document.getElementById('searchTips');

// Result areas
const resultIdle     = document.getElementById('resultIdle');
const resultList     = document.getElementById('resultList');
const resultCard     = document.getElementById('resultCard');
const resultNotFound = document.getElementById('resultNotFound');
const notFoundQuery  = document.getElementById('notFoundQuery');
const emptyDesc      = document.getElementById('emptyDesc');

// Record header
const resultName     = document.getElementById('resultName');
const resultAccount  = document.getElementById('resultAccount');
const headerEmail    = document.getElementById('headerEmail');
const headerMobile   = document.getElementById('headerMobile');
const headerBirthday = document.getElementById('headerBirthday');
const rowHeaderEmail = document.getElementById('rowHeaderEmail');
const rowHeaderMobile = document.getElementById('rowHeaderMobile');
const rowHeaderBirthday = document.getElementById('rowHeaderBirthday');
const recordAvatar   = document.getElementById('recordAvatar');

// Address & Work info
const detailPresentAddress   = document.getElementById('detailPresentAddress');
const detailPermanentAddress = document.getElementById('detailPermanentAddress');
const detailNatureOfWork     = document.getElementById('detailNatureOfWork');
const detailEmployment       = document.getElementById('detailEmployment');

// Account tab
const detailDpd              = document.getElementById('detailDpd');
const detailEndoDate         = document.getElementById('detailEndoDate');
const detailPlacement        = document.getElementById('detailPlacement');
const detailAccountId        = document.getElementById('detailAccountId');
const detailApproveDate      = document.getElementById('detailApproveDate');
const detailTotalAmountDue   = document.getElementById('detailTotalAmountDue');
const detailPrincipalBalance = document.getElementById('detailPrincipalBalance');
const detailFeesDues         = document.getElementById('detailFeesDues');

// Reference inline (three-column layout)
const detailRefNameInline         = document.getElementById('detailRefNameInline');
const detailRefRelationshipInline = document.getElementById('detailRefRelationshipInline');
const detailRefMobileInline       = document.getElementById('detailRefMobileInline');
const refAvatarInline             = document.getElementById('refAvatarInline');

// Discount calculator
const discountInput           = document.getElementById('discountInput');
const detailAdjFeesDues       = document.getElementById('detailAdjFeesDues');
const detailDiscountedBalance = document.getElementById('detailDiscountedBalance');
const rowDiscountInput        = document.getElementById('rowDiscountInput');

// Raw numeric values for the currently-displayed record
let _rawFeesDues    = null;
let _rawTotalAmtDue = null;

/* ─── Upload interactions ───────────────────────────────── */
browseBtn.addEventListener('click', (e) => { e.stopPropagation(); fileInput.click(); });

uploadZone.addEventListener('click', (e) => {
  if (e.target !== browseBtn) fileInput.click();
});

fileInput.addEventListener('change', (e) => {
  if (e.target.files.length) processFile(e.target.files[0]);
});

uploadZone.addEventListener('dragover', (e) => {
  e.preventDefault();
  uploadZone.classList.add('drag-over');
});

['dragleave', 'dragend'].forEach(ev =>
  uploadZone.addEventListener(ev, () => uploadZone.classList.remove('drag-over'))
);

uploadZone.addEventListener('drop', (e) => {
  e.preventDefault();
  uploadZone.classList.remove('drag-over');
  const file = e.dataTransfer.files[0];
  if (file) processFile(file);
});

/* ─── Date formatting ───────────────────────────────────── */
function formatDate(raw) {
  if (raw === '' || raw === null || raw === undefined) return '';

  if (typeof raw === 'number') {
    const date = XLSX.SSF.parse_date_code(raw);
    if (date) {
      const d = String(date.d).padStart(2, '0');
      const m = String(date.m).padStart(2, '0');
      const y = date.y;
      return `${d}/${m}/${y}`;
    }
  }

  if (raw instanceof Date) {
    const d = String(raw.getDate()).padStart(2, '0');
    const m = String(raw.getMonth() + 1).padStart(2, '0');
    const y = raw.getFullYear();
    return `${d}/${m}/${y}`;
  }

  const str = String(raw).trim();
  if (!str) return '';

  if (/^\d{1,2}\/\d{1,2}\/\d{4}$/.test(str)) {
    const [dd, mm, yyyy] = str.split('/');
    return `${dd.padStart(2,'0')}/${mm.padStart(2,'0')}/${yyyy}`;
  }

  if (/^\d{4}[-\/]\d{1,2}[-\/]\d{1,2}$/.test(str)) {
    const parts = str.split(/[-\/]/);
    return `${parts[2].padStart(2,'0')}/${parts[1].padStart(2,'0')}/${parts[0]}`;
  }

  return str;
}

/* ─── Currency formatting ───────────────────────────────── */
function formatCurrency(raw) {
  if (raw === '' || raw === null || raw === undefined) return '';
  // If already a number (as XLSX often delivers financial cells), use directly
  if (typeof raw === 'number') {
    return raw.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  }
  const cleaned = String(raw).replace(/[^0-9.\-]/g, '');
  if (!cleaned || cleaned === '-') return String(raw).trim();
  const num = parseFloat(cleaned);
  if (isNaN(num)) return String(raw).trim();
  return num.toLocaleString('en-US', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  });
}

/* ─── Parse raw number ──────────────────────────────────── */
function parseRawNumber(raw) {
  if (raw === '' || raw === null || raw === undefined) return null;
  // Native number from XLSX
  if (typeof raw === 'number') return raw;
  const cleaned = String(raw).replace(/[^0-9.\-]/g, '');
  if (!cleaned || cleaned === '-') return null;
  const num = parseFloat(cleaned);
  return isNaN(num) ? null : num;
}

/* ─── Avatar initials ───────────────────────────────────── */
function getInitials(name) {
  if (!name) return '?';
  const parts = name.trim().split(/\s+/).filter(Boolean);
  if (parts.length >= 2) return (parts[0][0] + parts[parts.length - 1][0]).toUpperCase();
  return name.slice(0, 2).toUpperCase();
}

/* ─── File processing ───────────────────────────────────── */
function processFile(file) {
  const validExt = /\.(xlsx|xls)$/i.test(file.name);
  const validTypes = [
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    'application/vnd.ms-excel',
  ];

  if (!validExt && !validTypes.includes(file.type)) {
    showPill('err', `"${file.name}" is not a valid Excel file.`);
    return;
  }

  showPill('warn', `Reading "${file.name}"…`);
  records = [];

  const reader = new FileReader();
  reader.onload = (e) => parseWorkbook(e.target.result, file.name);
  reader.onerror = () => showPill('err', 'Failed to read file.');
  reader.readAsArrayBuffer(file);
}

function parseWorkbook(arrayBuffer, fileName) {
  try {
    const workbook = XLSX.read(arrayBuffer, { type: 'array' });

    const sheetName = workbook.SheetNames.find(
      n => n.trim().toUpperCase() === 'ACTIVE'
    );

    if (!sheetName) {
      showPill('err', `No "ACTIVE" sheet found in "${fileName}".`);
      return;
    }

    const sheet = workbook.Sheets[sheetName];
    const rows  = XLSX.utils.sheet_to_json(sheet, { defval: '' });

    if (!rows.length) {
      showPill('err', 'The "ACTIVE" sheet appears to be empty.');
      return;
    }

    const headers  = Object.keys(rows[0]);

    // Normalize a string: lowercase, collapse all spaces/underscores/hyphens
    const norm = (s) => String(s).toLowerCase().replace(/[\s_\-]+/g, '');

    const normalizedHeaders = headers.map(h => ({ key: h, n: norm(h) }));

    // Find a column by trying each alias in order; first match wins
    const findCol = (...aliases) => {
      for (const alias of aliases) {
        const target = norm(alias);
        const found = normalizedHeaders.find(h => h.n === target);
        if (found) return found.key;
      }
      // Last-resort: partial contains match on first alias
      const target = norm(aliases[0]);
      const partial = normalizedHeaders.find(h => h.n.includes(target) || target.includes(h.n));
      return partial ? partial.key : null;
    };

    const acctKey      = findCol('ACCOUNT NUMBER', 'ACCOUNTNUMBER', 'ACCT', 'ACCOUNT_NO', 'ACCOUNTNO');
    const nameKey      = findCol('NAME', 'FULLNAME', 'FULL_NAME', 'CLIENT_NAME', 'CLIENTNAME');

    if (!acctKey || !nameKey) {
      const missing = [];
      if (!acctKey) missing.push('"ACCOUNT NUMBER"');
      if (!nameKey) missing.push('"NAME"');
      showPill('err', `Missing column(s): ${missing.join(', ')}`);
      return;
    }

    // Optional columns — each accepts multiple possible header names
    const mobileKey     = findCol('MOBILE PROPER', 'MOBILE', 'MOBILE_NUMBER', 'MOBILENUMBER', 'CONTACT_NUMBER', 'PHONE');
    const emailKey      = findCol('EMAIL_ADDRESS', 'EMAIL', 'EMAILADDRESS', 'EMAIL ADDRESS');
    const bdateKey      = findCol('BIRTH_DATE', 'BIRTHDATE', 'BIRTH DATE', 'DATE_OF_BIRTH', 'DATEOFBIRTH', 'DOB');
    const presentKey    = findCol('PRESENT_ADDRESS', 'PRESENT ADDRESS', 'PRESENTADDRESS', 'CURRENT_ADDRESS', 'CURRENTADDRESS');
    const permanentKey  = findCol('PERMANENT_ADDRESS', 'PERMANENT ADDRESS', 'PERMANENTADDRESS');
    const natureKey     = findCol('NATURE_OF_WORK', 'NATURE OF WORK', 'NATUREOFWORK', 'WORK_NATURE');
    const employKey     = findCol('EMPLOYMENT_DETAILS', 'EMPLOYMENT DETAILS', 'EMPLOYMENTDETAILS', 'EMPLOYER', 'EMPLOYMENT');
    const refFirstKey   = findCol('CONTACT_REFERENCE_FIRST_NAME', 'REFERENCE_FIRST_NAME', 'REF_FIRSTNAME', 'REF FIRST NAME');
    const refLastKey    = findCol('CONTACT_REFERENCE_LAST_NAME', 'REFERENCE_LAST_NAME', 'REF_LASTNAME', 'REF LAST NAME');
    const refRelKey     = findCol('CONTACT_REFERENCE_RELATIONSHIP', 'REFERENCE_RELATIONSHIP', 'REF_RELATIONSHIP', 'REF RELATIONSHIP');
    const refMobileKey  = findCol('CONTACT_REFERENCE_MOBILE_NUMBER', 'REFERENCE_MOBILE', 'REF_MOBILE', 'REF MOBILE', 'REF MOBILE NUMBER');
    const dpdKey        = findCol('DPD_', 'DPD', 'DAYS_PAST_DUE', 'DAYS PAST DUE');
    const receiveDateKey= findCol('RECEIVED DATE', 'RECEIVED_DATE', 'RECEIVEDDATE', 'ENDO_DATE', 'ENDODATE', 'ENDO DATE');
    const placementKey  = findCol('PLACEMENT');
    const accountIdKey  = findCol('ACCOUNT_ID', 'ACCOUNT ID', 'ACCOUNTID', 'ACC_ID');
    const approveDateKey= findCol('APPROVED_DATE', 'APPROVED DATE', 'APPROVEDDATE', 'APPROVE_DATE', 'APPROVE DATE');
    const obAdjKey      = findCol('OB adjustments', 'OB_ADJUSTMENTS', 'OB ADJUSTMENTS', 'TOTAL_AMOUNT_DUE', 'TOTAL AMOUNT DUE', 'TOTALAMOUNTDUE', 'OB_ADJ', 'OBADJ');
    const prinKey       = findCol('PRIN', 'PRINCIPAL', 'PRINCIPAL_BALANCE', 'PRINCIPAL BALANCE', 'PRINCIPALBALANCE');
    const feesDuesKey   = findCol('FEES DUES', 'FEES_DUES', 'FEESDUES', 'FEES_DUE', 'FEES DUE', 'FEESDUE', 'TOTAL_FEES', 'TOTAL FEES');

    // Debug: log resolved column keys to browser console
    console.table({ acctKey, nameKey, mobileKey, emailKey, bdateKey, presentKey, permanentKey,
      natureKey, employKey, refFirstKey, refLastKey, refRelKey, refMobileKey, dpdKey,
      receiveDateKey, placementKey, accountIdKey, approveDateKey, obAdjKey, prinKey, feesDuesKey });
    console.log('All headers found in sheet:', headers);

    records = [];
    let loaded = 0;

    rows.forEach(row => {
      const acct = String(row[acctKey]).trim();
      if (!acct) return;

      let birthdate = bdateKey ? formatDate(row[bdateKey]) : '';

      const refFirst = refFirstKey ? String(row[refFirstKey] || '').trim() : '';
      const refLast  = refLastKey  ? String(row[refLastKey]  || '').trim() : '';
      const refName  = [refFirst, refLast].filter(Boolean).join(' ');

      records.push({
        acct,
        name:             String(row[nameKey]      || '').trim(),
        mobile:           mobileKey    ? String(row[mobileKey]    || '').trim() : '',
        email:            emailKey     ? String(row[emailKey]     || '').trim() : '',
        birthdate,
        presentAddress:   presentKey   ? String(row[presentKey]   || '').trim() : '',
        permanentAddress: permanentKey ? String(row[permanentKey] || '').trim() : '',
        natureOfWork:     natureKey    ? String(row[natureKey]    || '').trim() : '',
        employment:       employKey    ? String(row[employKey]    || '').trim() : '',
        refName,
        refRelationship:  refRelKey    ? String(row[refRelKey]    || '').trim() : '',
        refMobile:        refMobileKey ? String(row[refMobileKey] || '').trim() : '',
        dpd:              dpdKey        ? String(row[dpdKey]        || '').trim() : '',
        endoDate:         receiveDateKey? formatDate(row[receiveDateKey]) : '',
        placement:        placementKey  ? String(row[placementKey]  || '').trim() : '',
        accountId:        accountIdKey  ? String(row[accountIdKey]  || '').trim() : '',
        approveDate:      approveDateKey? formatDate(row[approveDateKey]) : '',
        totalAmountDue:   obAdjKey      ? formatCurrency(row[obAdjKey])      : '',
        principalBalance: prinKey       ? formatCurrency(row[prinKey])       : '',
        feesDues:         feesDuesKey   ? formatCurrency(row[feesDuesKey])   : '',
        rawTotalAmountDue: obAdjKey     ? parseRawNumber(row[obAdjKey])      : null,
        rawFeesDues:       feesDuesKey  ? parseRawNumber(row[feesDuesKey])   : null,
      });
      loaded++;
    });

    if (loaded === 0) {
      showPill('err', 'No valid account records found in the ACTIVE sheet.');
      return;
    }

    showPill('ok', `Loaded from ${fileName}`, `${loaded} records`);
    revealApp();

  } catch (err) {
    console.error(err);
    showPill('err', 'Could not parse the Excel file. It may be corrupted.');
  }
}

/* ─── DOM refs — loader ─────────────────────────────────── */
const pillLoader     = document.getElementById('pillLoader');
const pillLoaderText = document.getElementById('pillLoaderText');

/* ─── Pill status bar ───────────────────────────────────── */
function showPill(type, message, count = '') {
  fileStatusPill.style.display = 'flex';

  if (type === 'warn') {
    // Show animated loader, hide static pill elements
    pillLoader.style.display = 'flex';
    pillDot.style.display    = 'none';
    pillText.style.display   = 'none';
    pillCount.style.display  = 'none';
    pillLoaderText.textContent = message;
  } else {
    // Show static pill, hide loader
    pillLoader.style.display = 'none';
    pillDot.style.display    = '';
    pillText.style.display   = '';
    pillDot.className = 'pill-dot ' + type;
    pillText.textContent = message;
    if (count) {
      pillCount.textContent = count;
      pillCount.style.display = 'inline-flex';
    } else {
      pillCount.style.display = 'none';
    }
  }
}

/* ─── Reveal app shell, hide upload screen ──────────────── */
function revealApp() {
  // Animate out upload screen
  uploadScreen.style.transition = 'opacity 0.4s ease, transform 0.4s ease';
  uploadScreen.style.opacity = '0';
  uploadScreen.style.transform = 'scale(0.97)';

  setTimeout(() => {
    uploadScreen.style.display = 'none';
    appShell.style.display = 'grid';
    appShell.style.opacity = '0';
    appShell.style.transition = 'opacity 0.35s ease';

    // Show change file button
    changeFileBtn.style.display = 'flex';

    requestAnimationFrame(() => {
      appShell.style.opacity = '1';
    });

    if (emptyDesc) emptyDesc.textContent = 'Search for an account to view its full details here';

    searchInput.focus();
    resetResult();
  }, 380);
}

/* ─── Change File ───────────────────────────────────────── */
changeFileBtn.addEventListener('click', () => {
  records = [];
  fileInput.value = '';

  changeFileBtn.style.display = 'none';
  fileStatusPill.style.display = 'none';

  // Hide app shell, show upload screen
  appShell.style.transition = 'opacity 0.3s ease';
  appShell.style.opacity = '0';

  setTimeout(() => {
    appShell.style.display = 'none';
    uploadScreen.style.display = 'flex';
    uploadScreen.style.opacity = '0';
    uploadScreen.style.transform = 'scale(0.97)';
    uploadScreen.style.transition = 'opacity 0.35s ease, transform 0.35s ease';

    requestAnimationFrame(() => {
      uploadScreen.style.opacity = '1';
      uploadScreen.style.transform = 'scale(1)';
    });
  }, 280);

  resetResult();
});

/* ─── Search logic ───────────────────────────���──────────── */
let debounceTimer;

searchInput.addEventListener('input', () => {
  const val = searchInput.value.trim();
  clearBtn.style.display = val ? 'flex' : 'none';

  if (searchTips) searchTips.style.display = val ? 'none' : 'flex';

  clearTimeout(debounceTimer);
  debounceTimer = setTimeout(() => {
    if (!val) { resetResult(); return; }
    performSearch(val);
  }, 220);
});

clearBtn.addEventListener('click', () => {
  searchInput.value = '';
  clearBtn.style.display = 'none';
  if (searchTips) searchTips.style.display = 'flex';
  searchInput.focus();
  resetResult();
});

const MAX_RESULTS = 50;

function performSearch(query) {
  const q = query.trim().toUpperCase();
  if (!q) { resetResult(); return; }

  // For mobile searches: also try stripping common prefixes so "09171234567"
  // matches "+639171234567" and vice-versa
  const qDigits = q.replace(/\D/g, '');  // digits-only version of query

  const matches = [];
  for (const r of records) {
    if (matches.length >= MAX_RESULTS) break;
    const byAcct   = r.acct.toUpperCase().includes(q);
    const byName   = r.name.toUpperCase().includes(q);
    const byEmail  = r.email.toUpperCase().includes(q);

    // Mobile: match on the stored value directly, AND on digits-only comparison
    // so partial searches like "0917", "+63917", "917" all work
    const mobileUpper  = r.mobile.toUpperCase();
    const mobileDigits = r.mobile.replace(/\D/g, '');
    const byMobile = q
      ? (mobileUpper.includes(q) || (qDigits.length >= 3 && mobileDigits.includes(qDigits)))
      : false;

    if (byAcct || byName || byEmail || byMobile) {
      matches.push({ record: r, byAcct, byName, byEmail, byMobile });
    }
  }

  if (matches.length === 0) {
    showNotFound(query);
  } else if (matches.length === 1) {
    showResult(matches[0].record);
  } else {
    showResultList(matches, query);
  }
}

/* ─── Multi-result list ─────────────────────────────────── */
function showResultList(matches, query) {
  resultIdle.style.display     = 'none';
  resultCard.style.display     = 'none';
  resultNotFound.style.display = 'none';
  resultList.style.display     = 'flex';
  resultList.style.animation   = 'none';
  void resultList.offsetWidth;
  resultList.style.animation   = 'slide-up .22s cubic-bezier(.34,1.56,.64,1)';

  const cap = matches.length >= MAX_RESULTS
    ? `<div class="rl-cap">Showing first ${MAX_RESULTS} matches — refine your search</div>`
    : '';

  resultList.innerHTML = `
    <div class="rl-header">
      <span class="rl-count">${matches.length} match${matches.length > 1 ? 'es' : ''}</span>
      <span class="rl-hint">Select a record</span>
    </div>
    ${cap}
    <div class="rl-items" id="rlItems"></div>
  `;

  const container = resultList.querySelector('#rlItems');

  matches.forEach(({ record: r, byAcct, byName, byEmail, byMobile }) => {
    const item = document.createElement('button');
    item.className = 'rl-item';

    const badges = [];
    if (byAcct)   badges.push('<span class="rl-badge rl-badge--acct">Acct #</span>');
    if (byName)   badges.push('<span class="rl-badge rl-badge--name">Name</span>');
    if (byEmail)  badges.push('<span class="rl-badge rl-badge--email">Email</span>');
    if (byMobile) badges.push('<span class="rl-badge rl-badge--mobile">Mobile</span>');

    item.innerHTML = `
      <div class="rl-item-main">
        <span class="rl-item-name">${highlight(r.name, query)}</span>
        <span class="rl-item-acct">${highlight(r.acct, query)}</span>
      </div>
      <div class="rl-item-sub">
        ${r.email  ? `<span class="rl-item-email">${highlight(r.email, query)}</span>` : ''}
        ${r.mobile && byMobile ? `<span class="rl-item-mobile">${highlight(r.mobile, query)}</span>` : ''}
        <span class="rl-item-badges">${badges.join('')}</span>
      </div>
    `;

    item.addEventListener('click', () => {
      showResult(r);
      document.querySelector('.panel--right').scrollIntoView({ behavior: 'smooth' });
    });
    container.appendChild(item);
  });
}

function highlight(text, query) {
  if (!text) return '';
  const idx = text.toUpperCase().indexOf(query.toUpperCase());
  if (idx === -1) return escHtml(text);
  return (
    escHtml(text.slice(0, idx)) +
    `<mark>${escHtml(text.slice(idx, idx + query.length))}</mark>` +
    escHtml(text.slice(idx + query.length))
  );
}

function escHtml(str) {
  return str.replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
}

/* ─── Set a field value ─────────────────────────────────── */
function setField(el, value) {
  const item = el.closest('.field-item') || el.closest('.info-card') || el.closest('.ref-detail') || el.closest('.fin-card');
  if (item) item.style.display = '';
  if (!value) {
    el.textContent = '—';
    el.classList.add('field-value--empty');
  } else {
    el.textContent = value;
    el.classList.remove('field-value--empty');
  }
}

/* ─── Set header contact field ──────────────────────────── */
function setHeaderContactField(el, container, value) {
  if (!value) {
    container.style.display = 'none';
  } else {
    container.style.display = 'flex';
    el.textContent = value;
  }
}

/* ─── Show full record ──────────────────────────────────── */
function showResult(r) {
  resultIdle.style.display     = 'none';
  resultList.style.display     = 'none';
  resultNotFound.style.display = 'none';
  resultCard.style.display     = 'block';
  resultCard.style.animation   = 'none';
  void resultCard.offsetWidth;
  resultCard.style.animation   = 'card-enter .3s cubic-bezier(.34,1.56,.64,1)';

  // Header
  resultName.textContent   = r.name || '(No name)';
  
  // Header contact info
  setHeaderContactField(headerEmail, rowHeaderEmail, r.email);
  setHeaderContactField(headerMobile, rowHeaderMobile, r.mobile);
  setHeaderContactField(headerBirthday, rowHeaderBirthday, r.birthdate);
  
  // Account number now appears in Account section
  resultAccount.textContent = r.acct;

  // Address & Work info (displayed below header)
  setField(detailPresentAddress, r.presentAddress);
  setField(detailPermanentAddress, r.permanentAddress);
  setField(detailNatureOfWork, r.natureOfWork);
  setField(detailEmployment, r.employment);

  // Account tab
  setField(detailAccountId, r.accountId);
  setField(detailDpd, r.dpd);
  setField(detailPlacement, r.placement);
  setField(detailApproveDate, r.approveDate);
  setField(detailEndoDate, r.endoDate);

  // Financial cards
  detailTotalAmountDue.textContent   = r.totalAmountDue   || '—';
  detailPrincipalBalance.textContent = r.principalBalance || '—';
  detailFeesDues.textContent         = r.feesDues         || '—';

  // Reference inline (three-column layout)
  if (detailRefNameInline) {
    detailRefNameInline.textContent = r.refName || '—';
  }
  if (detailRefRelationshipInline) {
    if (r.refRelationship) {
      detailRefRelationshipInline.textContent = r.refRelationship;
      detailRefRelationshipInline.style.display = '';
    } else {
      detailRefRelationshipInline.style.display = 'none';
    }
  }
  if (detailRefMobileInline) {
    detailRefMobileInline.textContent = r.refMobile || '—';
  }

  // Discount calculator — store raw values and always show the panel
  _rawFeesDues    = r.rawFeesDues;
  _rawTotalAmtDue = r.rawTotalAmountDue;

  rowDiscountInput.style.display = '';

  const hasNums = _rawFeesDues !== null && _rawTotalAmtDue !== null;
  if (hasNums) {
    const existingPct = parseFloat(discountInput.value);
    const pct = (!isNaN(existingPct) && existingPct >= 0 && existingPct <= 100) ? existingPct : 0;
    const adjFees       = Math.round(_rawFeesDues * (pct / 100) * 100) / 100;
    const discountedBal = Math.round((_rawTotalAmtDue - adjFees) * 100) / 100;
    detailAdjFeesDues.textContent       = formatCurrency(adjFees);
    detailDiscountedBalance.textContent = formatCurrency(discountedBal);
  } else {
    detailAdjFeesDues.textContent       = '—';
    detailDiscountedBalance.textContent = '—';
  }
}

/* ─── Discount calculation ──────────────────────────────── */
discountInput.addEventListener('input', recalcDiscount);

function recalcDiscount() {
  if (_rawFeesDues === null || _rawTotalAmtDue === null) {
    detailAdjFeesDues.textContent       = '—';
    detailDiscountedBalance.textContent = '—';
    return;
  }

  let pct = parseFloat(discountInput.value);

  if (isNaN(pct) || discountInput.value === '') pct = 0;
  if (pct < 0)   { pct = 0;   discountInput.value = '0'; }
  if (pct > 100) { pct = 100; discountInput.value = '100'; }

  const adjFees       = Math.round(_rawFeesDues * (pct / 100) * 100) / 100;
  const discountedBal = Math.round((_rawTotalAmtDue - adjFees) * 100) / 100;

  detailAdjFeesDues.textContent       = formatCurrency(adjFees);
  detailDiscountedBalance.textContent = formatCurrency(discountedBal);
}

/* ─── Not Found ─────────────────────────────────────────── */
function showNotFound(query) {
  resultIdle.style.display     = 'none';
  resultCard.style.display     = 'none';
  resultList.style.display     = 'none';
  resultNotFound.style.display = 'flex';
  resultNotFound.style.animation = 'none';
  void resultNotFound.offsetWidth;
  resultNotFound.style.animation = 'fade-in .25s ease';
  notFoundQuery.textContent = query;
}

/* ─── Reset ─────────────────────────────────────────────── */
function resetResult() {
  resultIdle.style.display     = 'flex';
  resultCard.style.display     = 'none';
  resultList.style.display     = 'none';
  resultNotFound.style.display = 'none';
  _rawFeesDues    = null;
  _rawTotalAmtDue = null;
}

fileInput.addEventListener('click', () => { fileInput.value = ''; });