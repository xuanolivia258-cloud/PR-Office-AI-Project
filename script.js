const defaultRecords = [
  { prPreparer: 'Olivia', prNumber: '705157580003567', prLineDescription: 'Computer', prCreationDate: '2026-10-03', prStatus: '—', poNumber: '7051H00005758', poCreationDate: '2026-11-26', needByDate: '', servicePeriodStartDate: '2026-10-30', servicePeriodEndDate: '2026-11-30', poLineStatus: '—', poLineAmount: 0, receivedAmount: 1000, billedAmount: 1000, sourceFile: 'procurement-projects.xlsx', sourceSheet: 'Projects' },
  { prPreparer: 'Elaine', prNumber: '12345678987654300', prLineDescription: '—', prCreationDate: '', prStatus: '—', poNumber: '7051H00003890', poCreationDate: '2026-11-25', needByDate: '', servicePeriodStartDate: '2026-09-30', servicePeriodEndDate: '2026-10-05', poLineStatus: '—', poLineAmount: 0, receivedAmount: 0, billedAmount: 0, sourceFile: 'procurement-projects.xlsx', sourceSheet: 'Projects' }
];
const records = defaultRecords.map(record => ({ ...record }));
const backendState = { remarks: {}, dismissedHighlights: new Set() };
let backendAvailable = false;
let backendLoading = false;
let backendReconnectTimer;
let xlsxLoadPromise;
const pendingChangesKey = 'pr-po-pending-changes';

function readPendingChanges() {
  try {
    const value = JSON.parse(localStorage.getItem(pendingChangesKey) || '{}');
    return {
      remarks: value.remarks && typeof value.remarks === 'object' ? value.remarks : {},
      highlights: value.highlights && typeof value.highlights === 'object' ? value.highlights : {}
    };
  } catch {
    return { remarks: {}, highlights: {} };
  }
}

function writePendingChanges(value) {
  try { localStorage.setItem(pendingChangesKey, JSON.stringify(value)); } catch { /* Best effort local queue. */ }
}

function queuePendingChange(type, key, value) {
  const pending = readPendingChanges();
  pending[type][key] = value;
  writePendingChanges(pending);
}

function clearPendingChange(type, key, value) {
  const pending = readPendingChanges();
  if (pending[type][key] !== value) return;
  delete pending[type][key];
  writePendingChanges(pending);
}

function scheduleBackendReconnect() {
  window.clearTimeout(backendReconnectTimer);
  backendReconnectTimer = window.setTimeout(loadBackendState, 1500);
}

async function flushPendingChanges() {
  const pending = readPendingChanges();
  for (const [key, value] of Object.entries(pending.remarks)) {
    await apiRequest('/api/remark', { method: 'PUT', body: JSON.stringify({ key, value }), retries: 5, retryDelay: 250 });
    clearPendingChange('remarks', key, value);
  }
  for (const [key, dismissed] of Object.entries(pending.highlights)) {
    await apiRequest('/api/highlight', { method: 'PUT', body: JSON.stringify({ key, dismissed }), retries: 5, retryDelay: 250 });
    clearPendingChange('highlights', key, dismissed);
  }
}

function ensureXlsxLibrary() {
  if (window.XLSX) return Promise.resolve(window.XLSX);
  if (!xlsxLoadPromise) {
    xlsxLoadPromise = new Promise((resolve, reject) => {
      const script = document.createElement('script');
      script.src = 'xlsx.full.min.js';
      script.onload = () => resolve(window.XLSX);
      script.onerror = () => reject(new Error('The Excel reader could not be loaded.'));
      document.head.append(script);
    });
  }
  return xlsxLoadPromise;
}

async function apiRequest(path, options = {}) {
  const { retries = 0, retryDelay = 300, ...requestOptions } = options;
  let lastError;
  for (let attempt = 0; attempt <= retries; attempt += 1) {
    try {
      const response = await fetch(path, {
        ...requestOptions,
        headers: { 'Content-Type': 'application/json', ...(requestOptions.headers || {}) }
      });
      const text = await response.text();
      let body = {};
      try { body = text ? JSON.parse(text) : {}; } catch { /* Retry non-JSON proxy errors. */ }
      if (!response.ok) throw new Error(body.error || `Request failed (${response.status}).`);
      return body;
    } catch (error) {
      lastError = error;
      if (attempt < retries) await new Promise(resolve => setTimeout(resolve, retryDelay * (attempt + 1)));
    }
  }
  throw lastError;
}

async function loadBackendState() {
  if (backendLoading) return;
  backendLoading = true;
  try {
    await apiRequest('/api/health');
    await flushPendingChanges();
    const state = await apiRequest('/api/state');
    records.splice(0, records.length, ...(Array.isArray(state.records) ? state.records : []));
    backendState.remarks = state.remarks || {};
    backendState.dismissedHighlights = new Set(state.dismissedHighlights || []);
    backendAvailable = true;
    const migrations = records.flatMap(item => {
      const key = remarkStorageKey(item);
      if (Object.prototype.hasOwnProperty.call(backendState.remarks, key)) return [];
      try {
        const localRemark = localStorage.getItem(key) || localStorage.getItem(`pr-po-remark:${item.prNumber}`);
        if (!localRemark) return [];
        backendState.remarks[key] = localRemark;
        return [apiRequest('/api/remark', { method: 'PUT', body: JSON.stringify({ key, value: localRemark }) })];
      } catch {
        return [];
      }
    });
    await Promise.allSettled(migrations);
    render();
    window.clearTimeout(backendReconnectTimer);
  } catch {
    backendAvailable = false;
    scheduleBackendReconnect();
  } finally {
    backendLoading = false;
  }
}

const tableBody = document.querySelector('#requestTableBody');
const searchInput = document.querySelector('#searchInput');
const resultCount = document.querySelector('#resultCount');
const modal = document.querySelector('#requestModal');
const toast = document.querySelector('#toast');
const settingsView = document.querySelector('#settingsView');
const personSearchForm = document.querySelector('#personSearchForm');
const personSearchInput = document.querySelector('#personSearchInput');
const personSearchResult = document.querySelector('#personSearchResult');
const peopleList = document.querySelector('#peopleList');
const accountMenuButton = document.querySelector('#accountMenuButton');
const accountMenu = document.querySelector('#accountMenu');
const languageToggle = document.querySelector('#languageToggle');
const languageToggleLabel = document.querySelector('#languageToggleLabel');
const excelFileInput = document.querySelector('#excelFileInput');
const excelDropZone = document.querySelector('#excelDropZone');
const dropPrompt = document.querySelector('#dropPrompt');
const excelFileList = document.querySelector('#excelFileList');
const importStatus = document.querySelector('#importStatus');
const confirmExcelImport = document.querySelector('#confirmExcelImport');
const createApplicationButton = document.querySelector('#createApplicationButton');
const applicationForm = document.querySelector('#applicationForm');
const applicationFormWindow = document.querySelector('#applicationFormWindow');
const applicationEmptyState = document.querySelector('#applicationEmptyState');
const prLineRows = document.querySelector('#prLineRows');
const initialPrLine = prLineRows.querySelector('.pr-line-fields');
const expenseLineRows = document.querySelector('#expenseLineRows');
const initialExpenseLine = expenseLineRows.querySelector('.expense-line-fields');
const supportingDropZone = document.querySelector('#supportingDropZone');
const supportingFileInput = document.querySelector('#supportingFileInput');
const supportingFileList = document.querySelector('#supportingFileList');
let supportingFiles = [];
let supportingFileUrls = [];
const applicationOverview = document.querySelector('#applicationOverview');
const applicationOverviewList = document.querySelector('#applicationOverviewList');
const applicationEmptyTitle = document.querySelector('#applicationEmptyTitle');
const applicationSearchInput = document.querySelector('#applicationSearchInput');
const applicationSelectedCount = document.querySelector('#applicationSelectedCount');
const batchTransferModeButton = document.querySelector('#batchTransferModeButton');
const bulkReceiverLabel = document.querySelector('#bulkReceiverLabel');
const bulkReceiverSelect = document.querySelector('#bulkReceiverSelect');
const bulkTransferReceiverButton = document.querySelector('#bulkTransferReceiverButton');
const saveApplicationButton = document.querySelector('#saveApplicationButton');
const addPrLineButton = document.querySelector('#addPrLineButton');
const addExpenseLineButton = document.querySelector('#addExpenseLineButton');
const receiverPieChart = document.querySelector('#receiverPieChart');
const receiverChartLegend = document.querySelector('#receiverChartLegend');
const receiverChartTotal = document.querySelector('#receiverChartTotal');
const applicationPeople = ['Elaine Hu', 'Olivia Fang', 'Jack Wang', 'Xingyue Jiang'];
const applicationReceiverColors = ['#5d8fd5', '#e19b42', '#d66f6f', '#a879cf'];
let activeApplicationReceiver = 'Elaine Hu';
let savedApplications = [];
let editingApplicationId = null;
let batchTransferMode = false;
const batchTransferSelection = new Set();

const chineseTranslations = {
  'Skip to content': '跳至主要内容',
  'Dashboard': '仪表板',
  'PR Application': 'PR 申请',
  'PR / PO Tracker': 'PR / PO 追踪',
  'Settings': '设置',
  'Log out': '退出登录',
  'Administrator': '管理员',
  'Open POs': '未结 PO',
  'Open PO lines with a PO number': '状态为未结且已有 PO 编号的行',
  'PO Pending Issuance': '待签发 PO',
  'POs currently highlighted in yellow': '当前以黄色高亮的 PO',
  'Date Attention Required': '日期需关注',
  'Due within one month or beyond target date': '一个月内到期或已超过目标日期',
  'PR Applications by Receiver': '按接收人统计 PR 申请',
  'Distribution of saved applications': '已保存申请的分布',
  'Total Applications': '申请总数',
  '＋ Create': '＋ 新建',
  'Search': '搜索',
  'No applications': '暂无申请',
  'Transfer to': '转给',
  'Select receiver': '选择接收人',
  'Transfer Receiver': '批量转接收人',
  'Batch Transfer': '批量转移',
  'Cancel Batch Transfer': '取消批量转移',
  'Saved PR applications assigned to this receiver will appear here.': '分配给该接收人的 PR 申请将显示在这里。',
  'PR Number': 'PR 编号',
  'PR No.': 'PR 编号',
  'PR Overview': 'PR 概述',
  'PR Line No.': 'PR 行号',
  'PR Description': 'PR 描述',
  'Category': '类别',
  'Currency': '币种',
  'Amount Before Tax': '税前金额',
  'Need By Date (for Items)': '需求日期（物品）',
  'Service Start Date': '服务开始日期',
  'Service End Date': '服务结束日期',
  'Ship-to Address': '收货地址',
  '＋ Add Line': '＋ 添加一行',
  'Request & Approval': '申请与审批',
  'Receiver and approval routing': '接收人与审批流程',
  'Requestor': '申请人',
  'Receiver': '接收人',
  'Acceptor': '验收人',
  'Approval Department Code and Name': '审批部门编码和名称',
  'Approval Project Code': '审批项目编码',
  'Direct Supervisor': '直属主管',
  'Second Supervisor': '第二级主管',
  'Final Approver': '最终审批人',
  'If project approval is required, please enter the department code and name as well': '如需项目审批，请同时填写部门编码和名称',
  'Expense Allocation': '费用分摊',
  'Department and project cost allocation': '部门与项目费用分摊',
  'Department Code': '部门编码',
  'Project Code': '项目编码',
  'Proportion / Amount': '比例 / 金额',
  'If allocated to a project team, please enter the department code as well': '如分摊至项目组，请同时填写部门编码',
  'Supporting Documents': '支持文件',
  'Drag and drop files here': '将文件拖放到此处',
  'Images, email messages (.eml, .msg), documents, spreadsheets, PDFs, ZIP files, and other formats are supported': '支持图片、邮件（.eml、.msg）、文档、表格、PDF、ZIP 及其他格式',
  'PR template, request approval email, quotation if applicable': 'PR 模板、需求审批邮件、报价（如有）',
  'Save': '保存',
  'Permission Management': '权限管理',
  'ACCESS CONTROL': '访问控制',
  'Administrators can view all PR / PO data and use every system function.': '管理员可以查看所有 PR / PO 数据并使用系统全部功能。',
  'Assigned people': '已分配人员',
  'Add administrator': '添加管理员',
  'Name / Employee ID': '姓名 / 员工编号',
  '＋ Import Record': '＋ 导入记录',
  'PR Preparer': 'PR 创建人',
  'PR Line Description': 'PR 行描述',
  'PR Creation Date': 'PR 创建日期',
  'PR Status': 'PR 状态',
  'PO No.': 'PO 编号',
  'PO Creation Date': 'PO 创建日期',
  'Need By Date': '需求日期',
  'Service Period Start Date': '服务期开始日期',
  'Service Period End Date': '服务期结束日期',
  'PO Line Status': 'PO 行状态',
  'PO Line Amount': 'PO 行金额',
  'Received Amount': '已收货金额',
  'Billed Amount': '已开票金额',
  'Remark': '备注',
  'Actions': '操作',
  'Import from Excel': '从 Excel 导入',
  'Drop one or more Excel files. All worksheets will be read and combined.': '拖入一个或多个 Excel 文件，系统将读取并合并所有工作表。',
  'Drag & drop Excel file here': '将 Excel 文件拖放到此处',
  'Release to import .xlsx, .xls or .csv': '松开以导入 .xlsx、.xls 或 .csv 文件',
  'The importer reads the 14 PR / PO tracking fields from every worksheet and ignores other columns.': '系统读取每个工作表中的 14 个 PR / PO 追踪字段，并忽略其他列。',
  'Import Record': '导入记录',
  'Sign in as Local Test User': '以本地测试用户身份登录',
  'You have logged out': '您已退出登录',
  'Your PR and PO tracking data remains available when you sign back in.': '重新登录后，PR 和 PO 追踪数据仍然可用。'
};
const englishTranslations = Object.fromEntries(Object.entries(chineseTranslations).map(([english, chinese]) => [chinese, english]));
let currentLanguage = 'en';

function translateElement(root, translations) {
  const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
  const textNodes = [];
  while (walker.nextNode()) textNodes.push(walker.currentNode);
  textNodes.forEach(node => {
    const original = node.nodeValue;
    const value = original.trim();
    if (!translations[value]) return;
    node.nodeValue = original.replace(value, translations[value]);
  });
  root.querySelectorAll?.('[placeholder]').forEach(element => {
    const value = element.getAttribute('placeholder');
    const placeholderTranslations = currentLanguage === 'zh'
      ? { 'PR Number': 'PR 编号', 'Enter a name or employee ID': '输入姓名或员工编号', 'PR, PO, requestor, description...': '搜索 PR、PO、申请人或描述...' }
      : { 'PR 编号': 'PR Number', '输入姓名或员工编号': 'Enter a name or employee ID', '搜索 PR、PO、申请人或描述...': 'PR, PO, requestor, description...' };
    if (placeholderTranslations[value]) element.setAttribute('placeholder', placeholderTranslations[value]);
  });
}

function setLanguage(language, persist = true) {
  currentLanguage = language === 'zh' ? 'zh' : 'en';
  document.documentElement.lang = currentLanguage === 'zh' ? 'zh-CN' : 'en';
  translateElement(document.body, currentLanguage === 'zh' ? chineseTranslations : englishTranslations);
  languageToggleLabel.textContent = currentLanguage === 'zh' ? 'EN' : '中文';
  const label = currentLanguage === 'zh' ? '切换为英文' : 'Switch to Chinese';
  languageToggle.setAttribute('aria-label', label);
  languageToggle.title = label;
  if (applicationSelectedCount) updateBulkTransferControls();
  if (persist) {
    try { localStorage.setItem('pr-office-language', currentLanguage); } catch { /* Keep the current session language. */ }
  }
}

languageToggle.addEventListener('click', () => setLanguage(currentLanguage === 'en' ? 'zh' : 'en'));

try {
  const storedApplications = JSON.parse(localStorage.getItem('pr-applications') || '[]');
  if (Array.isArray(storedApplications)) savedApplications = storedApplications;
} catch {
  savedApplications = [];
}

function openSupportingFileDatabase() {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open('pr-office-supporting-files', 1);
    request.onupgradeneeded = () => {
      if (!request.result.objectStoreNames.contains('files')) request.result.createObjectStore('files', { keyPath: 'id' });
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
}

async function storeSupportingFile(file) {
  const id = `${Date.now()}-${Math.random().toString(16).slice(2)}`;
  const database = await openSupportingFileDatabase();
  await new Promise((resolve, reject) => {
    const transaction = database.transaction('files', 'readwrite');
    transaction.objectStore('files').put({ id, name: file.name, size: file.size, type: file.type, blob: file });
    transaction.oncomplete = resolve;
    transaction.onerror = () => reject(transaction.error);
  });
  database.close();
  return { id, name: file.name, size: file.size, type: file.type };
}

async function loadSupportingFile(file) {
  if (file instanceof Blob || file.blob instanceof Blob || !file.id) return file;
  const database = await openSupportingFileDatabase();
  try {
    const storedFile = await new Promise((resolve, reject) => {
      const request = database.transaction('files', 'readonly').objectStore('files').get(file.id);
      request.onsuccess = () => resolve(request.result);
      request.onerror = () => reject(request.error);
    });
    return storedFile?.blob ? { ...file, blob: storedFile.blob } : file;
  } finally {
    database.close();
  }
}

async function downloadSupportingFile(file) {
  let blob = file instanceof Blob ? file : (file.blob instanceof Blob ? file.blob : null);
  try {
    if (!blob && file.id) {
      const database = await openSupportingFileDatabase();
      const storedFile = await new Promise((resolve, reject) => {
        const request = database.transaction('files', 'readonly').objectStore('files').get(file.id);
        request.onsuccess = () => resolve(request.result);
        request.onerror = () => reject(request.error);
      });
      database.close();
      blob = storedFile?.blob || null;
    }
  } catch {
    showToast('This file could not be loaded. Please try again.');
    return;
  }
  if (!blob) {
    showToast('This file is unavailable for download.');
    return;
  }
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = file.name || 'supporting-document';
  document.body.appendChild(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), 60000);
}
const poContextMenu = document.createElement('div');
poContextMenu.className = 'po-context-menu';
poContextMenu.hidden = true;
poContextMenu.innerHTML = '<button type="button">Restore Highlight</button>';
document.body.append(poContextMenu);

const assignedPeople = [
  { id: 'local-test-user', name: 'Local Test User', role: 'Administrator', initialAdmin: true }
];

let pendingPerson = null;
let pendingExcelFiles = [];
let contextMenuItem = null;
let toastTimer = null;
let pendingUndoAction = null;

function money(value) {
  if (value === '' || value === null || value === undefined) return '—';
  return new Intl.NumberFormat('en-US', { minimumFractionDigits: 0, maximumFractionDigits: 2 }).format(Number(value) || 0);
}

function display(value) {
  return value === '' || value === null || value === undefined ? '—' : String(value);
}

function escapeHtml(value) {
  return display(value).replace(/[&<>'"]/g, character => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', "'": '&#39;', '"': '&quot;' }[character]));
}

function escapeAttribute(value) {
  return String(value ?? '').replace(/[&<>'"]/g, character => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', "'": '&#39;', '"': '&quot;' }[character]));
}

function remarkStorageKey(item) {
  const hasPoNumber = item.poNumber && item.poNumber !== '—';
  return `pr-po-remark:${hasPoNumber ? `po:${item.poNumber}` : `pr:${item.prNumber}`}`;
}

function savedRemark(item) {
  const key = remarkStorageKey(item);
  if (Object.prototype.hasOwnProperty.call(backendState.remarks, key)) return backendState.remarks[key];
  try {
    return localStorage.getItem(key) || localStorage.getItem(`pr-po-remark:${item.prNumber}`) || '';
  } catch {
    return '';
  }
}

function clearPreviousImportState() {
  backendState.dismissedHighlights.clear();
  try {
    const removablePrefixes = ['pr-po-creation-highlight-dismissed:'];
    const keysToRemove = [];
    for (let index = 0; index < localStorage.length; index += 1) {
      const key = localStorage.key(index);
      if (key && removablePrefixes.some(prefix => key.startsWith(prefix))) keysToRemove.push(key);
    }
    keysToRemove.forEach(key => localStorage.removeItem(key));
  } catch {
    // Continue the import if browser storage is unavailable.
  }
}

function poHighlightKey(item) {
  return `pr-po-creation-highlight-dismissed:${item.prNumber}:${item.poNumber}:${item.poCreationDate}`;
}

function isPoHighlightDismissed(item) {
  if (backendState.dismissedHighlights.has(poHighlightKey(item))) return true;
  try {
    return localStorage.getItem(poHighlightKey(item)) === 'true';
  } catch {
    return false;
  }
}

async function persistRemark(item, value) {
  const key = remarkStorageKey(item);
  backendState.remarks[key] = value;
  queuePendingChange('remarks', key, value);
  try {
    localStorage.setItem(key, value);
  } catch {
    // The backend remains the primary data store.
  }
  try {
    await apiRequest('/api/remark', { method: 'PUT', body: JSON.stringify({ key, value }), retries: 5, retryDelay: 250 });
    clearPendingChange('remarks', key, value);
    backendAvailable = true;
    return true;
  } catch {
    backendAvailable = false;
    scheduleBackendReconnect();
    return true;
  }
}

async function persistHighlight(item, dismissed) {
  const key = poHighlightKey(item);
  queuePendingChange('highlights', key, dismissed);
  if (dismissed) backendState.dismissedHighlights.add(key);
  else backendState.dismissedHighlights.delete(key);
  try {
    if (dismissed) localStorage.setItem(key, 'true');
    else localStorage.removeItem(key);
  } catch {
    // The persistent change queue remains the fallback.
  }
  try {
    await apiRequest('/api/highlight', { method: 'PUT', body: JSON.stringify({ key, dismissed }), retries: 5, retryDelay: 250 });
    clearPendingChange('highlights', key, dismissed);
    backendAvailable = true;
    return true;
  } catch {
    backendAvailable = false;
    scheduleBackendReconnect();
    return true;
  }
}

function isPoWithinHighlightWindow(item) {
  if (!item.poNumber || item.poNumber === '—' || !item.poCreationDate) return false;
  const creationTime = new Date(item.poCreationDate).getTime();
  if (!Number.isFinite(creationTime)) return false;
  return Math.abs(Date.now() - creationTime) <= 48 * 60 * 60 * 1000;
}

function isRecentPo(item) {
  return isPoWithinHighlightWindow(item) && !isPoHighlightDismissed(item);
}

function statusClass(value) {
  if (value === 'Approved' || value === 'PO Released' || value === 'Delivered') return 'status success';
  if (value === 'Rejected') return 'status danger';
  if (value === 'Pending Approval' || value === 'PO Processing') return 'status warning';
  return 'status';
}

function isOverdue(item) {
  return item.needByDate && item.poLineStatus !== 'PO Released' && item.poLineStatus !== 'Delivered' && item.needByDate < new Date().toISOString().slice(0, 10);
}

function strictLocalDate(value) {
  const match = String(value || '').trim().match(/^(\d{4})[-./](\d{1,2})[-./](\d{1,2})$/);
  if (!match) return null;
  const year = Number(match[1]);
  const month = Number(match[2]);
  const day = Number(match[3]);
  const date = new Date(year, month - 1, day);
  return date.getFullYear() === year && date.getMonth() === month - 1 && date.getDate() === day ? date : null;
}

function isWithinOrPastMonthBefore(value) {
  const target = strictLocalDate(value);
  if (!target) return false;
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  target.setHours(0, 0, 0, 0);
  const previousMonth = new Date(target.getFullYear(), target.getMonth() - 1, 1);
  const lastDayOfPreviousMonth = new Date(previousMonth.getFullYear(), previousMonth.getMonth() + 1, 0).getDate();
  const warningStart = new Date(previousMonth.getFullYear(), previousMonth.getMonth(), Math.min(target.getDate(), lastDayOfPreviousMonth));
  return today >= warningStart;
}

function hasUpcomingDateWarning(item) {
  return [item.needByDate, item.servicePeriodEndDate].some(isWithinOrPastMonthBefore);
}

function updateMetrics() {
  document.querySelector('#openPoCount').textContent = records.filter(item =>
    String(item.poLineStatus || '').trim().toLowerCase() === 'open'
    && item.poNumber
    && item.poNumber !== '—'
  ).length;
  document.querySelector('#poPendingIssuanceCount').textContent = records.filter(isRecentPo).length;
  document.querySelector('#dateAttentionCount').textContent = records.filter(hasUpcomingDateWarning).length;
}

function render() {
  const query = searchInput.value.trim().toLowerCase();
  const filtered = records.filter(item => {
    const matchesText = !query || [item.prNumber, item.poNumber, item.prPreparer, item.prLineDescription].some(value => String(value || '').toLowerCase().includes(query));
    return matchesText;
  });

  tableBody.replaceChildren();
  filtered.forEach(item => {
    const row = document.createElement('tr');
    if (hasUpcomingDateWarning(item)) row.classList.add('upcoming-date-row');
    const highlightPo = isRecentPo(item);
    row.innerHTML = `
      <td>${escapeHtml(item.prPreparer)}</td>
      <td>${escapeHtml(item.prNumber)}</td>
      <td>${escapeHtml(item.prLineDescription)}</td>
      <td>${escapeHtml(item.prCreationDate)}</td>
      <td><span class="${statusClass(item.prStatus)}">${escapeHtml(item.prStatus)}</span></td>
      <td>${highlightPo ? `<button class="po-number recent-po-highlight" type="button" title="PO created within the last 48 hours. Click to remove highlight." aria-label="PO ${escapeAttribute(item.poNumber)} was created within 48 hours. Click to remove highlight.">${escapeHtml(item.poNumber)}</button>` : `<span class="po-number" tabindex="0">${escapeHtml(item.poNumber)}</span>`}</td>
      <td>${escapeHtml(item.poCreationDate)}</td>
      <td>${escapeHtml(item.needByDate)}${isOverdue(item) ? '<small class="overdue-label">Overdue</small>' : ''}</td>
      <td>${escapeHtml(item.servicePeriodStartDate)}</td>
      <td>${escapeHtml(item.servicePeriodEndDate)}</td>
      <td><span class="${statusClass(item.poLineStatus)}">${escapeHtml(item.poLineStatus)}</span></td>
      <td>${money(item.poLineAmount)}</td>
      <td>${money(item.receivedAmount)}</td>
      <td>${money(item.billedAmount)}</td>
      <td><input class="remark-input" type="text" aria-label="Remark for PR ${escapeAttribute(item.prNumber)}" placeholder="Add a remark" value="${escapeAttribute(item.remark ?? savedRemark(item))}"></td>`;
    const remarkInput = row.querySelector('.remark-input');
    const saveRemark = async () => {
      window.clearTimeout(item.remarkSaveTimer);
      const valueToSave = remarkInput.value;
      item.remark = valueToSave;
      remarkInput.dataset.saveState = 'saving';
      const saved = await persistRemark(item, valueToSave);
      remarkInput.dataset.saveState = saved ? 'saved' : 'error';
      remarkInput.title = saved ? 'Saved automatically' : 'Not saved';
    };
    remarkInput.addEventListener('input', () => {
      item.remark = remarkInput.value;
      window.clearTimeout(item.remarkSaveTimer);
      item.remarkSaveTimer = window.setTimeout(saveRemark, 350);
    });
    remarkInput.addEventListener('blur', saveRemark);
    const poHighlight = row.querySelector('.recent-po-highlight');
    poHighlight?.addEventListener('click', () => {
      void persistHighlight(item, true);
      render();
      showUndoToast('PO highlight removed.', () => {
        void persistHighlight(item, false);
        render();
        showToast('PO highlight restored.');
      });
    });
    row.querySelector('.po-number')?.addEventListener('contextmenu', event => {
      event.preventDefault();
      contextMenuItem = item;
      poContextMenu.hidden = false;
      const menuWidth = 170;
      const menuHeight = 44;
      poContextMenu.style.left = `${Math.min(event.clientX, window.innerWidth - menuWidth - 8)}px`;
      poContextMenu.style.top = `${Math.min(event.clientY, window.innerHeight - menuHeight - 8)}px`;
      poContextMenu.querySelector('button').focus();
    });
    tableBody.append(row);
  });

  resultCount.textContent = `${filtered.length} record${filtered.length === 1 ? '' : 's'}`;
  updateMetrics();
}

function showToast(message) {
  window.clearTimeout(toastTimer);
  pendingUndoAction = null;
  const toastHost = applicationFormWindow.hidden ? document.body : applicationFormWindow;
  if (toast.parentElement !== toastHost) toastHost.appendChild(toast);
  toast.textContent = message;
  toast.classList.add('show');
  toastTimer = window.setTimeout(() => toast.classList.remove('show'), 2400);
}

function showUndoToast(message, undo) {
  window.clearTimeout(toastTimer);
  pendingUndoAction = undo;
  const toastHost = applicationFormWindow.hidden ? document.body : applicationFormWindow;
  if (toast.parentElement !== toastHost) toastHost.appendChild(toast);
  toast.replaceChildren(document.createTextNode(message));
  const undoButton = document.createElement('button');
  undoButton.type = 'button';
  undoButton.className = 'toast-undo';
  undoButton.textContent = 'Undo';
  toast.append(undoButton);
  toast.classList.add('show');
  toastTimer = window.setTimeout(() => {
    pendingUndoAction = null;
    toast.classList.remove('show');
  }, 5000);
}

toast.addEventListener('click', event => {
  if (!event.target.classList.contains('toast-undo') || !pendingUndoAction) return;
  const undo = pendingUndoAction;
  pendingUndoAction = null;
  undo();
});

poContextMenu.querySelector('button').addEventListener('click', () => {
  const item = contextMenuItem;
  poContextMenu.hidden = true;
  if (!item) return;
  void persistHighlight(item, false);
  render();
  showToast(isPoWithinHighlightWindow(item) ? 'PO highlight restored.' : 'This PO is outside the 48-hour highlight window.');
});

document.addEventListener('click', event => {
  if (!poContextMenu.contains(event.target)) poContextMenu.hidden = true;
});

document.addEventListener('keydown', event => {
  if (event.key === 'Escape') poContextMenu.hidden = true;
});

searchInput.addEventListener('input', render);

function showView(view, sourceButton = null) {
  const validView = ['dashboard', 'application', 'requests', 'settings'].includes(view) ? view : 'dashboard';
  document.querySelectorAll('.nav-item').forEach(item => item.classList.remove('active'));
  if (sourceButton) sourceButton.classList.add('active');
  document.querySelector('#dashboardView').hidden = validView !== 'dashboard';
  document.querySelector('#applicationView').hidden = validView !== 'application';
  settingsView.hidden = validView !== 'settings';
  const placeholder = validView === 'requests';
  document.querySelector('#placeholderView').hidden = !placeholder;
  try {
    localStorage.setItem('pr-po-current-view', validView);
  } catch {
    // Keep navigation working if browser storage is unavailable.
  }
}

document.querySelectorAll('.nav-item').forEach(button => button.addEventListener('click', () => {
  showView(button.dataset.view, button);
}));

createApplicationButton.addEventListener('click', () => {
  editingApplicationId = null;
  saveApplicationButton.textContent = 'Save';
  applicationForm.reset();
  prLineRows.replaceChildren(initialPrLine);
  expenseLineRows.replaceChildren(initialExpenseLine);
  supportingFiles = [];
  renderSupportingFiles();
  updateLineRemoveControls();
  setApplicationFormMode(false);
  applicationEmptyState.hidden = true;
  applicationOverview.hidden = true;
  applicationFormWindow.hidden = false;
  document.body.classList.add('form-window-open');
  applicationForm.querySelector('input, textarea').focus();
});

document.querySelector('#addPrLineButton').addEventListener('click', () => {
  const newLine = initialPrLine.cloneNode(true);
  newLine.querySelectorAll('input, textarea').forEach(field => { field.value = ''; });
  prLineRows.appendChild(newLine);
  updateLineRemoveControls();
  newLine.querySelector('input, textarea').focus();
});

document.querySelector('#addExpenseLineButton').addEventListener('click', () => {
  const newLine = initialExpenseLine.cloneNode(true);
  newLine.querySelectorAll('input').forEach(input => { input.value = ''; });
  expenseLineRows.appendChild(newLine);
  updateLineRemoveControls();
  newLine.querySelector('input').focus();
});

function addLineRemoveControls(container, rowSelector) {
  const rows = [...container.querySelectorAll(rowSelector)];
  rows.forEach(row => row.querySelector('.line-remove-button')?.remove());
  rows.slice(1).forEach(row => {
    const removeButton = document.createElement('button');
    removeButton.className = 'line-remove-button';
    removeButton.type = 'button';
    removeButton.setAttribute('aria-label', 'Remove this line');
    removeButton.title = 'Remove this line';
    removeButton.innerHTML = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 7h16M9 7V4h6v3M7 7l1 13h8l1-13M10 11v5M14 11v5"/></svg>';
    removeButton.addEventListener('click', () => {
      const nextRow = row.nextSibling;
      row.remove();
      updateLineRemoveControls();
      showUndoToast('Line removed.', () => {
        container.insertBefore(row, nextRow);
        updateLineRemoveControls();
      });
    });
    row.appendChild(removeButton);
  });
}

function updateLineRemoveControls() {
  addLineRemoveControls(prLineRows, '.pr-line-fields');
  addLineRemoveControls(expenseLineRows, '.expense-line-fields');
}

function formatFileSize(bytes) {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

function renderSupportingFiles() {
  supportingFileUrls.forEach(url => URL.revokeObjectURL(url));
  supportingFileUrls = [];
  supportingFileList.replaceChildren();
  supportingFiles.forEach((file, index) => {
    const item = document.createElement('div');
    item.className = 'supporting-file-item';
    item.innerHTML = `<span class="supporting-file-icon" aria-hidden="true">▤</span><a class="supporting-file-download"><strong></strong><small></small></a><button class="supporting-file-remove" type="button" aria-label="Remove file">×</button>`;
    const downloadLink = item.querySelector('.supporting-file-download');
    downloadLink.querySelector('strong').textContent = file.name;
    downloadLink.querySelector('small').textContent = formatFileSize(file.size);
    const blob = file instanceof Blob ? file : (file.blob instanceof Blob ? file.blob : null);
    if (blob) {
      const url = URL.createObjectURL(blob);
      supportingFileUrls.push(url);
      downloadLink.href = url;
      downloadLink.download = file.name || 'supporting-document';
      downloadLink.setAttribute('aria-label', `Download ${file.name || 'supporting document'}`);
    } else {
      downloadLink.href = '#';
      downloadLink.setAttribute('role', 'button');
      downloadLink.addEventListener('click', event => {
        event.preventDefault();
        void downloadSupportingFile(file);
      });
    }
    item.querySelector('.supporting-file-remove').addEventListener('click', () => {
      supportingFiles.splice(index, 1);
      renderSupportingFiles();
    });
    supportingFileList.appendChild(item);
  });
}

function addSupportingFiles(files) {
  supportingFiles.push(...Array.from(files));
  renderSupportingFiles();
}

function setApplicationFormMode(readOnly) {
  applicationForm.classList.toggle('application-form-readonly', readOnly);
  saveApplicationButton.hidden = readOnly;
  addPrLineButton.hidden = readOnly;
  addExpenseLineButton.hidden = readOnly;
  applicationForm.querySelectorAll('input, textarea, select').forEach(field => { field.disabled = readOnly; });
}

function setNamedValue(name, value) {
  const field = applicationForm.elements.namedItem(name);
  if (field && !('length' in field && !field.tagName)) field.value = value || '';
}

function fillApplicationLine(row, record, index) {
  const values = {
    'prOverview[]': record.prOverview?.[index],
    'prLineNo[]': record.prLineNo?.[index],
    'prDescription[]': record.prDescription?.[index],
    'category[]': record.category?.[index],
    'currency[]': record.currency?.[index],
    'amountBeforeTax[]': record.amountBeforeTax?.[index],
    'needByDate[]': record.needByDate?.[index],
    'serviceStartDate[]': record.serviceStartDate?.[index],
    'serviceEndDate[]': record.serviceEndDate?.[index],
    'shipToAddress[]': record.shipToAddress?.[index]
  };
  row.querySelectorAll('input, textarea').forEach(field => { field.value = values[field.name] || ''; });
}

async function openApplicationView(record, mode = 'view') {
  applicationForm.reset();
  prLineRows.replaceChildren(initialPrLine);
  expenseLineRows.replaceChildren(initialExpenseLine);
  const prLineCount = Math.max(record.prOverview?.length || 0, record.prLineNo?.length || 0, 1);
  for (let index = 1; index < prLineCount; index += 1) prLineRows.appendChild(initialPrLine.cloneNode(true));
  [...prLineRows.querySelectorAll('.pr-line-fields')].forEach((row, index) => fillApplicationLine(row, record, index));

  const expenseLineCount = Math.max(record.expensePrLineNo?.length || 0, 1);
  for (let index = 1; index < expenseLineCount; index += 1) expenseLineRows.appendChild(initialExpenseLine.cloneNode(true));
  [...expenseLineRows.querySelectorAll('.expense-line-fields')].forEach((row, index) => {
    const values = [record.expensePrLineNo?.[index], record.expenseDepartmentCode?.[index], record.expenseProjectCode?.[index], record.expenseProportionAmount?.[index]];
    row.querySelectorAll('input').forEach((field, fieldIndex) => { field.value = values[fieldIndex] || ''; });
  });
  updateLineRemoveControls();

  setNamedValue('requestor', record.requestor);
  setNamedValue('receiver', record.receiver);
  setNamedValue('acceptor', record.acceptor);
  setNamedValue('approvalDepartment', record.approvalDepartment);
  setNamedValue('approvalProject', record.approvalProject);
  setNamedValue('directSupervisor', record.directSupervisor);
  setNamedValue('secondSupervisor', record.secondSupervisor);
  setNamedValue('finalApprover', record.finalApprover);
  supportingFiles = record.supportingDocuments
    ? await Promise.all(record.supportingDocuments.map(async file => {
      try {
        return await loadSupportingFile({ ...file });
      } catch {
        return { ...file };
      }
    }))
    : [];
  renderSupportingFiles();
  const readOnly = mode === 'view';
  editingApplicationId = mode === 'edit' ? record.id : null;
  saveApplicationButton.textContent = mode === 'edit' ? 'Update' : 'Save';
  setApplicationFormMode(readOnly);
  applicationEmptyState.hidden = true;
  applicationOverview.hidden = true;
  applicationFormWindow.hidden = false;
  document.body.classList.add('form-window-open');
}

function renderApplicationOverview() {
  const searchQuery = applicationSearchInput.value.trim().toLowerCase();
  const records = savedApplications.filter(record => record.receiver === activeApplicationReceiver
    && (!searchQuery || String(record.prNumber || '').toLowerCase().includes(searchQuery)));
  applicationEmptyTitle.textContent = searchQuery ? 'No matching applications' : 'No applications';
  applicationEmptyState.hidden = records.length > 0;
  applicationOverview.hidden = records.length === 0;
  applicationOverviewList.replaceChildren();

  applicationPeople.forEach(person => {
    const count = savedApplications.filter(record => record.receiver === person).length;
    document.querySelector(`[data-count-for="${person}"]`).textContent = count;
  });

  renderApplicationReceiverChart();
  updateBulkTransferControls();

  records.slice().reverse().forEach(record => {
    const card = document.createElement('article');
    card.className = 'application-overview-card';
    card.classList.toggle('batch-transfer-selectable', batchTransferMode);
    card.classList.toggle('batch-transfer-selected', batchTransferSelection.has(record.id));
    const selectCell = document.createElement('span');
    selectCell.className = 'application-select-cell';
    const checkbox = document.createElement('input');
    checkbox.type = 'checkbox';
    checkbox.checked = Boolean(record.selected);
    checkbox.title = 'Completed';
    checkbox.setAttribute('aria-label', `Mark PR application ${record.prNumber || ''} complete`.replace(/\s+/g, ' ').trim());
    checkbox.addEventListener('click', event => event.stopPropagation());
    checkbox.addEventListener('keydown', event => event.stopPropagation());
    checkbox.addEventListener('change', () => {
      const previousValue = Boolean(record.selected);
      record.selected = checkbox.checked;
      try {
        localStorage.setItem('pr-applications', JSON.stringify(savedApplications));
      } catch {
        record.selected = previousValue;
        checkbox.checked = previousValue;
        showToast('Completion status could not be saved. Please try again.');
      }
    });
    selectCell.appendChild(checkbox);
    card.appendChild(selectCell);
    const prNumberInput = document.createElement('input');
    prNumberInput.className = 'application-pr-number-input';
    prNumberInput.type = 'text';
    prNumberInput.value = record.prNumber || '';
    prNumberInput.setAttribute('aria-label', 'PR Number');
    prNumberInput.addEventListener('click', event => event.stopPropagation());
    prNumberInput.addEventListener('keydown', event => event.stopPropagation());
    let prNumberSaveTimer;
    const savePrNumber = () => {
      clearTimeout(prNumberSaveTimer);
      try {
        localStorage.setItem('pr-applications', JSON.stringify(savedApplications));
      } catch {
        showToast('PR Number could not be saved. Please try again.');
      }
    };
    prNumberInput.addEventListener('input', () => {
      record.prNumber = prNumberInput.value;
      clearTimeout(prNumberSaveTimer);
      prNumberSaveTimer = setTimeout(savePrNumber, 250);
    });
    prNumberInput.addEventListener('change', savePrNumber);
    prNumberInput.addEventListener('blur', savePrNumber);
    card.appendChild(prNumberInput);
    const values = [
      record.approvalDepartment || '—',
      record.requestor || '—',
      record.prOverview?.filter(Boolean).join(' | ') || '—',
      record.amountBeforeTax?.filter(Boolean).join(' | ') || '—',
      record.currency?.filter(Boolean).join(' | ') || '—'
    ];
    values.forEach(value => {
      const cell = document.createElement('span');
      cell.textContent = value;
      cell.title = value;
      card.appendChild(cell);
    });
    const actions = document.createElement('span');
    actions.className = 'application-row-actions';
    const menuButton = document.createElement('button');
    menuButton.className = 'application-row-menu-button';
    menuButton.type = 'button';
    menuButton.textContent = '⋯';
    menuButton.setAttribute('aria-label', 'Application actions');
    menuButton.setAttribute('aria-haspopup', 'menu');
    menuButton.setAttribute('aria-expanded', 'false');
    const actionMenu = document.createElement('span');
    actionMenu.className = 'application-row-menu';
    actionMenu.setAttribute('role', 'menu');
    actionMenu.hidden = true;
    const editButton = document.createElement('button');
    editButton.type = 'button';
    editButton.textContent = 'Edit';
    editButton.setAttribute('role', 'menuitem');
    editButton.setAttribute('aria-label', `Edit PR application ${record.prNumber || ''}`.trim());
    editButton.addEventListener('click', event => {
      event.stopPropagation();
      void openApplicationView(record, 'edit');
    });
    const copyButton = document.createElement('button');
    copyButton.type = 'button';
    copyButton.textContent = 'Copy';
    copyButton.setAttribute('role', 'menuitem');
    copyButton.setAttribute('aria-label', `Copy PR application ${record.prNumber || ''}`.trim());
    copyButton.addEventListener('click', event => {
      event.stopPropagation();
      void openApplicationView(record, 'copy');
    });
    menuButton.addEventListener('click', event => {
      event.stopPropagation();
      document.querySelectorAll('.application-row-menu').forEach(menu => {
        if (menu !== actionMenu) menu.hidden = true;
      });
      document.querySelectorAll('.application-row-menu-button').forEach(button => {
        if (button !== menuButton) button.setAttribute('aria-expanded', 'false');
      });
      actionMenu.hidden = !actionMenu.hidden;
      menuButton.setAttribute('aria-expanded', String(!actionMenu.hidden));
    });
    actionMenu.addEventListener('click', event => event.stopPropagation());
    actionMenu.append(editButton, copyButton);
    actions.append(menuButton, actionMenu);
    card.appendChild(actions);
    card.tabIndex = 0;
    card.setAttribute('role', 'button');
    card.setAttribute('aria-label', batchTransferMode ? 'Select PR application for transfer' : 'View PR application');
    card.setAttribute('aria-selected', batchTransferMode ? String(batchTransferSelection.has(record.id)) : 'false');
    card.addEventListener('click', () => {
      if (batchTransferMode) {
        if (batchTransferSelection.has(record.id)) batchTransferSelection.delete(record.id);
        else batchTransferSelection.add(record.id);
        renderApplicationOverview();
        return;
      }
      openApplicationView(record);
    });
    card.addEventListener('keydown', event => {
      if (event.target !== card) return;
      if (event.key === 'Enter' || event.key === ' ') {
        event.preventDefault();
        if (batchTransferMode) {
          if (batchTransferSelection.has(record.id)) batchTransferSelection.delete(record.id);
          else batchTransferSelection.add(record.id);
          renderApplicationOverview();
        } else {
          openApplicationView(record);
        }
      }
    });
    applicationOverviewList.appendChild(card);
  });
}

applicationSearchInput.addEventListener('input', renderApplicationOverview);

function updateBulkTransferControls() {
  const selectedCount = savedApplications.filter(record => record.receiver === activeApplicationReceiver && batchTransferSelection.has(record.id)).length;
  applicationSelectedCount.textContent = currentLanguage === 'zh' ? `已选择 ${selectedCount} 项` : `${selectedCount} selected`;
  applicationSelectedCount.hidden = !batchTransferMode;
  bulkReceiverLabel.hidden = !batchTransferMode;
  bulkTransferReceiverButton.hidden = !batchTransferMode;
  batchTransferModeButton.textContent = batchTransferMode
    ? (currentLanguage === 'zh' ? '取消批量转移' : 'Cancel Batch Transfer')
    : (currentLanguage === 'zh' ? '批量转移' : 'Batch Transfer');
  const hasValidTarget = Boolean(bulkReceiverSelect.value) && bulkReceiverSelect.value !== activeApplicationReceiver;
  bulkTransferReceiverButton.disabled = selectedCount === 0 || !hasValidTarget;
}

function setBatchTransferMode(enabled) {
  batchTransferMode = Boolean(enabled);
  batchTransferSelection.clear();
  bulkReceiverSelect.value = '';
  renderApplicationOverview();
}

batchTransferModeButton.addEventListener('click', () => setBatchTransferMode(!batchTransferMode));
bulkReceiverSelect.addEventListener('change', updateBulkTransferControls);
bulkTransferReceiverButton.addEventListener('click', () => {
  const newReceiver = bulkReceiverSelect.value;
  const selectedRecords = savedApplications.filter(record => record.receiver === activeApplicationReceiver && batchTransferSelection.has(record.id));
  if (!selectedRecords.length || !newReceiver || newReceiver === activeApplicationReceiver) return;
  const previousReceiver = activeApplicationReceiver;
  selectedRecords.forEach(record => {
    record.receiver = newReceiver;
  });
  try {
    localStorage.setItem('pr-applications', JSON.stringify(savedApplications));
  } catch {
    selectedRecords.forEach(record => {
      record.receiver = previousReceiver;
    });
    showToast('Applications could not be transferred. Please try again.');
    return;
  }
  batchTransferMode = false;
  batchTransferSelection.clear();
  bulkReceiverSelect.value = '';
  renderApplicationOverview();
  showToast(currentLanguage === 'zh'
    ? `已将 ${selectedRecords.length} 条申请转给 ${newReceiver}`
    : `${selectedRecords.length} application${selectedRecords.length === 1 ? '' : 's'} transferred to ${newReceiver}.`);
});

function renderApplicationReceiverChart() {
  const counts = applicationPeople.map(person => savedApplications.filter(record => record.receiver === person).length);
  const total = counts.reduce((sum, count) => sum + count, 0);
  receiverChartTotal.textContent = String(total);
  receiverChartLegend.replaceChildren();

  let currentPercent = 0;
  const coloredSegmentCount = counts.filter(Boolean).length;
  const segments = counts.flatMap((count, index) => {
    if (!count || !total) return [];
    const start = currentPercent;
    currentPercent += (count / total) * 100;
    if (coloredSegmentCount === 1) return [`${applicationReceiverColors[index]} ${start}% ${currentPercent}%`];
    const halfGap = Math.min(.5, (currentPercent - start) / 4);
    return [
      `#fff ${start}% ${start + halfGap}%`,
      `${applicationReceiverColors[index]} ${start + halfGap}% ${currentPercent - halfGap}%`,
      `#fff ${currentPercent - halfGap}% ${currentPercent}%`
    ];
  });
  receiverPieChart.style.background = total ? `conic-gradient(${segments.join(', ')})` : '#edf2f7';
  receiverPieChart.setAttribute('aria-label', total
    ? applicationPeople.map((person, index) => `${person}: ${counts[index]}`).join(', ')
    : 'No saved PR applications');

  applicationPeople.forEach((person, index) => {
    const item = document.createElement('li');
    const percent = total ? ((counts[index] / total) * 100).toFixed(1) : '0.0';
    item.innerHTML = `<span class="receiver-legend-dot" style="--receiver-color:${applicationReceiverColors[index]}"></span><span class="receiver-legend-name">${person}<small>${counts[index]} application${counts[index] === 1 ? '' : 's'}</small></span><strong>${percent}%</strong>`;
    receiverChartLegend.appendChild(item);
  });
}

function closeApplicationRowMenus() {
  document.querySelectorAll('.application-row-menu').forEach(menu => { menu.hidden = true; });
  document.querySelectorAll('.application-row-menu-button').forEach(button => button.setAttribute('aria-expanded', 'false'));
}

document.addEventListener('click', closeApplicationRowMenus);
document.addEventListener('keydown', event => {
  if (event.key === 'Escape') closeApplicationRowMenus();
});

document.querySelectorAll('.application-nav-item[data-receiver]').forEach(button => {
  button.addEventListener('click', () => {
    batchTransferMode = false;
    batchTransferSelection.clear();
    bulkReceiverSelect.value = '';
    activeApplicationReceiver = button.dataset.receiver;
    document.querySelectorAll('.application-nav-item[data-receiver]').forEach(item => item.classList.toggle('active', item === button));
    renderApplicationOverview();
  });
});

supportingDropZone.addEventListener('click', () => supportingFileInput.click());
supportingDropZone.addEventListener('keydown', event => {
  if (event.key === 'Enter' || event.key === ' ') {
    event.preventDefault();
    supportingFileInput.click();
  }
});
supportingFileInput.addEventListener('change', () => {
  addSupportingFiles(supportingFileInput.files);
  supportingFileInput.value = '';
});
['dragenter', 'dragover'].forEach(type => supportingDropZone.addEventListener(type, event => {
  event.preventDefault();
  supportingDropZone.classList.add('drag-over');
}));
['dragleave', 'drop'].forEach(type => supportingDropZone.addEventListener(type, event => {
  event.preventDefault();
  supportingDropZone.classList.remove('drag-over');
}));
supportingDropZone.addEventListener('drop', event => addSupportingFiles(event.dataTransfer.files));

document.querySelector('#cancelApplicationButton').addEventListener('click', () => {
  editingApplicationId = null;
  saveApplicationButton.textContent = 'Save';
  applicationForm.reset();
  prLineRows.replaceChildren(initialPrLine);
  expenseLineRows.replaceChildren(initialExpenseLine);
  supportingFiles = [];
  renderSupportingFiles();
  updateLineRemoveControls();
  setApplicationFormMode(false);
  applicationFormWindow.hidden = true;
  document.body.classList.remove('form-window-open');
  renderApplicationOverview();
});

applicationForm.addEventListener('submit', async event => {
  event.preventDefault();
  const data = new FormData(applicationForm);
  const receiver = data.get('receiver');
  if (!receiver) {
    showToast('Please select a receiver before saving.');
    applicationForm.querySelector('[name="receiver"]').focus();
    return;
  }
  let storedSupportingDocuments;
  try {
    storedSupportingDocuments = await Promise.all(supportingFiles.map(file => file.id ? file : storeSupportingFile(file)));
  } catch {
    showToast('Supporting documents could not be saved. Please try again.');
    return;
  }
  const existingRecordIndex = editingApplicationId
    ? savedApplications.findIndex(application => application.id === editingApplicationId)
    : -1;
  const existingRecord = existingRecordIndex >= 0 ? savedApplications[existingRecordIndex] : null;
  const record = {
    id: existingRecord?.id || `${Date.now()}-${Math.random().toString(16).slice(2)}`,
    savedAt: existingRecord?.savedAt || new Date().toISOString(),
    updatedAt: new Date().toISOString(),
    selected: existingRecord?.selected || false,
    receiver,
    prNumber: existingRecord?.prNumber || '',
    requestor: data.get('requestor') || '',
    acceptor: data.get('acceptor') || '',
    approvalDepartment: data.get('approvalDepartment') || '',
    approvalProject: data.get('approvalProject') || '',
    directSupervisor: data.get('directSupervisor') || '',
    secondSupervisor: data.get('secondSupervisor') || '',
    finalApprover: data.get('finalApprover') || '',
    prOverview: data.getAll('prOverview[]'),
    prLineNo: data.getAll('prLineNo[]'),
    prDescription: data.getAll('prDescription[]'),
    category: data.getAll('category[]'),
    currency: data.getAll('currency[]'),
    amountBeforeTax: data.getAll('amountBeforeTax[]'),
    needByDate: data.getAll('needByDate[]'),
    serviceStartDate: data.getAll('serviceStartDate[]'),
    serviceEndDate: data.getAll('serviceEndDate[]'),
    shipToAddress: data.getAll('shipToAddress[]'),
    expensePrLineNo: data.getAll('expensePrLineNo[]'),
    expenseDepartmentCode: data.getAll('expenseDepartmentCode[]'),
    expenseProjectCode: data.getAll('expenseProjectCode[]'),
    expenseProportionAmount: data.getAll('expenseProportionAmount[]'),
    supportingDocuments: storedSupportingDocuments
  };
  if (existingRecordIndex >= 0) savedApplications[existingRecordIndex] = record;
  else savedApplications.push(record);
  localStorage.setItem('pr-applications', JSON.stringify(savedApplications));
  activeApplicationReceiver = receiver;
  document.querySelectorAll('.application-nav-item[data-receiver]').forEach(item => item.classList.toggle('active', item.dataset.receiver === receiver));
  applicationFormWindow.hidden = true;
  editingApplicationId = null;
  saveApplicationButton.textContent = 'Save';
  document.body.classList.remove('form-window-open');
  applicationForm.reset();
  prLineRows.replaceChildren(initialPrLine);
  expenseLineRows.replaceChildren(initialExpenseLine);
  supportingFiles = [];
  renderSupportingFiles();
  updateLineRemoveControls();
  renderApplicationOverview();
  showToast(existingRecord ? 'PR application updated.' : 'PR application saved.');
});

updateLineRemoveControls();
renderApplicationOverview();

function closeAccountMenu() {
  accountMenu.hidden = true;
  accountMenuButton.setAttribute('aria-expanded', 'false');
}

accountMenuButton.addEventListener('click', event => {
  event.stopPropagation();
  const shouldOpen = accountMenu.hidden;
  accountMenu.hidden = !shouldOpen;
  accountMenuButton.setAttribute('aria-expanded', String(shouldOpen));
  if (shouldOpen) accountMenu.querySelector('[role="menuitem"]').focus();
});

document.querySelector('#accountSettingsButton').addEventListener('click', () => {
  closeAccountMenu();
  showView('settings');
});

document.querySelector('#logoutButton').addEventListener('click', () => {
  closeAccountMenu();
  document.body.classList.add('signed-out');
  document.querySelector('#signInAgainButton').focus();
});

document.querySelector('#signInAgainButton').addEventListener('click', () => {
  document.body.classList.remove('signed-out');
  const dashboardButton = document.querySelector('[data-view="dashboard"]');
  showView('dashboard', dashboardButton);
  accountMenuButton.focus();
});

document.addEventListener('click', event => {
  if (!event.target.closest('.account-menu-wrap')) closeAccountMenu();
});

document.addEventListener('keydown', event => {
  if (event.key === 'Escape' && !accountMenu.hidden) {
    closeAccountMenu();
    accountMenuButton.focus();
  }
});

function initials(name) {
  return name.split(/\s+/).map(part => part[0]).slice(0, 2).join('').toUpperCase();
}

function renderPeople() {
  peopleList.replaceChildren();
  document.querySelector('#assignedCount').textContent = assignedPeople.length;

  assignedPeople.forEach(person => {
    const row = document.createElement('div');
    row.className = 'person-row';

    const identity = document.createElement('div');
    identity.className = 'person-identity';
    const avatar = document.createElement('span');
    avatar.className = 'person-avatar';
    avatar.textContent = initials(person.name);
    const details = document.createElement('span');
    const name = document.createElement('strong');
    name.textContent = person.name;
    const employeeId = document.createElement('small');
    employeeId.textContent = person.id;
    details.append(name, employeeId);
    identity.append(avatar, details);

    const controls = document.createElement('div');
    controls.className = 'person-controls';
    const role = document.createElement('span');
    role.className = 'role-badge';
    role.textContent = 'Administrator';

    if (person.initialAdmin) {
      const label = document.createElement('span');
      label.className = 'initial-admin';
      label.textContent = 'Initial admin';
      controls.append(role, label);
    } else {
      const remove = document.createElement('button');
      remove.className = 'remove-person';
      remove.type = 'button';
      remove.textContent = 'Remove';
      remove.addEventListener('click', () => {
        const index = assignedPeople.indexOf(person);
        assignedPeople.splice(index, 1);
        renderPeople();
        showToast(`${person.name} was removed.`);
      });
      controls.append(role, remove);
    }

    row.append(identity, controls);
    peopleList.append(row);
  });
}

personSearchForm.addEventListener('submit', event => {
  event.preventDefault();
  const query = personSearchInput.value.trim();
  if (!query) return;
  const normalized = query.toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '');
  const displayName = query.replace(/\b\w/g, letter => letter.toUpperCase());
  pendingPerson = { id: normalized.startsWith('emp-') ? normalized.toUpperCase() : `EMP-${String(1048 + assignedPeople.length).padStart(4, '0')}`, name: displayName, role: 'Administrator', initialAdmin: false };
  document.querySelector('#searchAvatar').textContent = initials(displayName);
  document.querySelector('#searchName').textContent = displayName;
  document.querySelector('#searchEmployeeId').textContent = pendingPerson.id;
  personSearchResult.hidden = false;
});

document.querySelector('#addPersonButton').addEventListener('click', () => {
  if (!pendingPerson) return;
  const exists = assignedPeople.some(person => person.name.toLowerCase() === pendingPerson.name.toLowerCase());
  if (exists) {
    showToast('This person already has access.');
    return;
  }
  assignedPeople.push(pendingPerson);
  showToast(`${pendingPerson.name} was added as an Administrator.`);
  pendingPerson = null;
  personSearchResult.hidden = true;
  personSearchForm.reset();
  renderPeople();
});

document.querySelector('#newRequestButton').addEventListener('click', () => {
  modal.hidden = false;
  excelDropZone.focus();
  ensureXlsxLibrary().catch(() => {});
});

function closeModal() {
  modal.hidden = true;
  pendingExcelFiles = [];
  excelFileInput.value = '';
  renderPendingExcelFiles();
  confirmExcelImport.disabled = true;
  confirmExcelImport.textContent = 'Import Record';
  importStatus.textContent = '';
  importStatus.classList.remove('error');
}

document.querySelector('#closeModal').addEventListener('click', closeModal);
modal.addEventListener('click', event => { if (event.target === modal) closeModal(); });

function normalizedHeader(value) {
  return String(value).split('/')[0].toLowerCase().replace(/[^a-z0-9]/g, '');
}

const excelFields = {
  prPreparer: ['prpreparer', 'requestor', 'requester'],
  prNumber: ['prno', 'prnumber'],
  prLineDescription: ['prlinedescription', 'description'],
  prCreationDate: ['prcreationdate'],
  prStatus: ['prstatus'],
  poNumber: ['pono', 'ponumber'],
  poCreationDate: ['pocreationdate'],
  needByDate: ['needbydate', 'expectedpodate'],
  servicePeriodStartDate: ['serviceperiodstartdate'],
  servicePeriodEndDate: ['serviceperiodenddate'],
  poLineStatus: ['polinestatus', 'postatus'],
  poLineAmount: ['polineamount', 'amount', 'amountusd'],
  receivedAmount: ['receivedamount'],
  billedAmount: ['billedamount']
};

function excelValue(row, aliases) {
  const entries = Object.entries(row);
  for (const alias of aliases) {
    const match = entries.find(([key]) => normalizedHeader(key) === alias);
    if (match) return match[1];
  }
  return '';
}

function amountValue(value) {
  if (typeof value === 'number') return value;
  const parsed = Number(String(value || '').replace(/[$,\s]/g, ''));
  return Number.isFinite(parsed) ? parsed : 0;
}

function rowsFromWorksheet(sheet) {
  const matrix = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '', raw: true });
  const headerIndex = matrix.findIndex(row => {
    const headers = row.map(normalizedHeader);
    return headers.some(header => excelFields.prNumber.includes(header)) && headers.filter(header => Object.values(excelFields).some(aliases => aliases.includes(header))).length >= 2;
  });
  if (headerIndex < 0) return [];
  const headers = matrix[headerIndex];
  return matrix.slice(headerIndex + 1).map(values => Object.fromEntries(headers.map((header, index) => [header, values[index] ?? ''])));
}

function isoDate(value, fallback = '') {
  if (!value) return fallback;
  const text = String(value).trim();
  const dateMatch = text.match(/^(\d{4})[-./](\d{1,2})[-./](\d{1,2})$/);
  if (dateMatch) {
    const year = Number(dateMatch[1]);
    const month = Number(dateMatch[2]);
    const day = Number(dateMatch[3]);
    const checked = new Date(Date.UTC(year, month - 1, day));
    if (checked.getUTCFullYear() !== year || checked.getUTCMonth() !== month - 1 || checked.getUTCDate() !== day) return text;
    return `${dateMatch[1]}-${dateMatch[2].padStart(2, '0')}-${dateMatch[3].padStart(2, '0')}`;
  }
  const date = value instanceof Date ? value : new Date(text);
  if (Number.isNaN(date.getTime())) return String(value);
  return `${date.getUTCFullYear()}-${String(date.getUTCMonth() + 1).padStart(2, '0')}-${String(date.getUTCDate()).padStart(2, '0')}`;
}

function trackingDates(needByDate, servicePeriodStartDate, servicePeriodEndDate) {
  const startDate = isoDate(servicePeriodStartDate);
  const endDate = isoDate(servicePeriodEndDate);
  const hasServicePeriod = Boolean(startDate || endDate);
  return {
    needByDate: hasServicePeriod ? '' : isoDate(needByDate),
    servicePeriodStartDate: startDate,
    servicePeriodEndDate: endDate
  };
}

async function importExcelFiles(files) {
  if (!files.length) return;
  confirmExcelImport.disabled = true;
  confirmExcelImport.textContent = 'Importing...';
  importStatus.classList.remove('error');
  importStatus.textContent = `Reading ${files.length} file${files.length === 1 ? '' : 's'}...`;

  try {
    await ensureXlsxLibrary();
    const imported = [];
    for (const file of files) {
      const workbook = XLSX.read(await file.arrayBuffer(), { type: 'array', cellDates: true });
      workbook.SheetNames.forEach(sheetName => {
        rowsFromWorksheet(workbook.Sheets[sheetName]).forEach(row => {
          const value = field => excelValue(row, excelFields[field]);
          const prNumber = String(value('prNumber')).trim();
          if (!prNumber) return;
          const selectedDates = trackingDates(value('needByDate'), value('servicePeriodStartDate'), value('servicePeriodEndDate'));
          imported.push({
            prPreparer: String(value('prPreparer') || '—').trim(),
            prNumber,
            prLineDescription: String(value('prLineDescription') || '—').trim(),
            prCreationDate: isoDate(value('prCreationDate')),
            prStatus: String(value('prStatus') || '—').trim(),
            poNumber: String(value('poNumber') || '—').trim(),
            poCreationDate: isoDate(value('poCreationDate')),
            ...selectedDates,
            poLineStatus: String(value('poLineStatus') || '—').trim(),
            poLineAmount: amountValue(value('poLineAmount')),
            receivedAmount: amountValue(value('receivedAmount')),
            billedAmount: amountValue(value('billedAmount')),
            sourceFile: file.name,
            sourceSheet: sheetName
          });
        });
      });
    }

    if (!imported.length) throw new Error('No records were found. Make sure at least one worksheet includes the 14-column PR / PO template and a PR NO. value.');
    const savedState = await apiRequest('/api/import', { method: 'POST', body: JSON.stringify({ records: imported }), retries: 3, retryDelay: 400 });
    clearPreviousImportState();
    records.splice(0, records.length, ...(savedState.records || imported));
    backendState.remarks = savedState.remarks || {};
    backendState.dismissedHighlights = new Set(savedState.dismissedHighlights || []);
    backendAvailable = true;
    render();
    showToast(`${imported.length} Excel record${imported.length === 1 ? '' : 's'} imported. Previous records were replaced.`);
    closeModal();
  } catch (error) {
    importStatus.classList.add('error');
    importStatus.textContent = error.message || 'Unable to read this Excel file.';
    confirmExcelImport.disabled = false;
    confirmExcelImport.textContent = 'Import Record';
  }
}

function renderPendingExcelFiles() {
  excelFileList.replaceChildren();
  excelFileList.hidden = pendingExcelFiles.length === 0;
  confirmExcelImport.disabled = pendingExcelFiles.length === 0;

  pendingExcelFiles.forEach((file, index) => {
    const row = document.createElement('div');
    row.className = 'excel-file-preview';

    const icon = document.createElement('span');
    icon.className = 'excel-file-icon';
    icon.setAttribute('aria-hidden', 'true');
    icon.innerHTML = '<svg viewBox="0 0 24 24"><path d="M5 3h10l4 4v14H5z"/><path d="M15 3v5h4"/><path d="m8 12 4 5M12 12l-4 5"/></svg>';

    const details = document.createElement('span');
    details.className = 'excel-file-details';
    const name = document.createElement('strong');
    name.textContent = file.name;
    const status = document.createElement('small');
    status.textContent = 'Ready to import';
    details.append(name, status);

    const remove = document.createElement('button');
    remove.className = 'remove-excel-file';
    remove.type = 'button';
    remove.setAttribute('aria-label', `Remove ${file.name}`);
    remove.innerHTML = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 7h16M9 7V4h6v3M7 7l1 13h8l1-13M10 11v5M14 11v5"/></svg>';
    remove.addEventListener('click', () => {
      pendingExcelFiles.splice(index, 1);
      renderPendingExcelFiles();
    });

    row.append(icon, details, remove);
    excelFileList.append(row);
  });
}

function stageExcelFiles(files) {
  importStatus.classList.remove('error');
  const incoming = Array.from(files || []);
  const invalid = incoming.filter(file => !/\.(xlsx|xls|csv)$/i.test(file.name));
  const valid = incoming.filter(file => /\.(xlsx|xls|csv)$/i.test(file.name));

  valid.forEach(file => {
    const duplicate = pendingExcelFiles.some(existing => existing.name === file.name && existing.size === file.size && existing.lastModified === file.lastModified);
    if (!duplicate) pendingExcelFiles.push(file);
  });
  renderPendingExcelFiles();

  if (invalid.length) {
    importStatus.classList.add('error');
    importStatus.textContent = `${invalid.length} unsupported file${invalid.length === 1 ? '' : 's'} skipped.`;
    return;
  }
  importStatus.textContent = '';
}

['dragenter', 'dragover'].forEach(eventName => excelDropZone.addEventListener(eventName, event => {
  event.preventDefault();
  event.stopPropagation();
  excelDropZone.classList.add('drag-over');
  if (event.dataTransfer) event.dataTransfer.dropEffect = 'copy';
}));

['dragleave', 'drop'].forEach(eventName => excelDropZone.addEventListener(eventName, event => {
  event.preventDefault();
  event.stopPropagation();
  excelDropZone.classList.remove('drag-over');
}));

excelDropZone.addEventListener('drop', event => {
  stageExcelFiles(event.dataTransfer?.files);
});

excelFileInput.addEventListener('change', () => {
  stageExcelFiles(excelFileInput.files);
});

confirmExcelImport.addEventListener('click', () => importExcelFiles([...pendingExcelFiles]));

async function initialize() {
  renderPeople();
  render();
  let initialView = 'dashboard';
  try {
    const storedView = localStorage.getItem('pr-po-current-view');
    if (['dashboard', 'application', 'requests', 'settings'].includes(storedView)) initialView = storedView;
  } catch {
    // Use Dashboard when browser storage is unavailable.
  }
  showView(initialView, document.querySelector(`[data-view="${initialView}"]`));
  let savedLanguage = 'en';
  try { savedLanguage = localStorage.getItem('pr-office-language') || 'en'; } catch { /* Use English by default. */ }
  setLanguage(savedLanguage, false);
  const translationObserver = new MutationObserver(mutations => {
    if (currentLanguage !== 'zh') return;
    mutations.forEach(mutation => mutation.addedNodes.forEach(node => translateElement(node, chineseTranslations)));
  });
  translationObserver.observe(document.body, { childList: true, subtree: true });
  document.documentElement.classList.remove('app-loading');
  void loadBackendState();
}

initialize();
