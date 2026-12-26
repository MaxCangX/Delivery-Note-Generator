'use strict';
const { t, date, number, field } = zhCN;
let applicationSettings = {};
const displayDate = value => date(value, applicationSettings.dateFormat);
const displayNumber = value => number(value, applicationSettings.numberFormat === 'grouped');
const el=Object.fromEntries([...document.querySelectorAll('[id]')].map(x=>[x.id,x]));
const state={rows:[],page:0,size:50,total:0,filtered:0,sortBy:'sourceOrder',sortDirection:'asc',selected:new SelectionModel(),token:0};
let importedColumns = [];
const esc=v=>String(v??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const create=(tag,className='')=>{const node=document.createElement(tag);if(className)node.className=className;return node};
function errorMessage(error) {
  if (typeof error?.message === 'string' && /^\p{Script=Han}/u.test(error.message)) return error.message;
  console.error('Renderer operation failed:', error?.stack || error?.message || String(error));
  return t('internal');
}

function importIssue(code) {
  const messages = { MAPPING_REQUIRED: 'mappingRequired', REQUIRED: 'valueRequired',
    INVALID_NUMBER: 'invalidQuantity', INVALID_DATE: 'invalidDate', DUPLICATE_ROW: 'duplicateRow' };
  return t(messages[code] || 'validation');
}

function templateWarning(message) {
  if (message.startsWith('Multiple matching')) return '检测到多个相同字段，请核对并确认填入位置。';
  if (message.startsWith('Only the selected')) return t('templateFirstSheet');
  if (message.startsWith('Detail or footer')) return t('templateDetail');
  if (message.startsWith('QR region')) return t('templateQr');
  return '请核对模板的字段映射和预览。';
}

const openWorkbookButton = create('button', 'secondary-button');
openWorkbookButton.id = 'open-local-workbook';
openWorkbookButton.textContent = '打开 Excel（只读）';
el['select-file'].before(openWorkbookButton);
openWorkbookButton.onclick = async () => {
  openWorkbookButton.disabled = true;
  try {
    const result = await window.desktopApp.excel.openPreview();
    if (!result.canceled) await openExcelPreview('local-file', result.id);
  } catch (error) {
    toast(errorMessage(error));
  } finally {
    openWorkbookButton.disabled = false;
  }
};
const businessImportButton = create('button', 'secondary-button');
businessImportButton.id = 'identify-business-file';
businessImportButton.textContent = '识别已填写文件';
openWorkbookButton.after(businessImportButton);
businessImportButton.onclick = identifyBusinessDocument;

function parseMapping() {
  const editor = document.querySelector('.template-editor');
  if (!editor) throw new Error('请选择模板。');
  return editor.readMapping();
}
document.addEventListener('invalid', event => {
  const input = event.target;
  input.setCustomValidity('');
  if (input.validity.valueMissing) input.setCustomValidity('请填写此项。');
  else if (input.validity.rangeUnderflow) input.setCustomValidity('数值不能小于 ' + input.min + '。');
  else if (input.validity.rangeOverflow) input.setCustomValidity('数值不能大于 ' + input.max + '。');
  else if (!input.validity.valid) input.setCustomValidity('请输入符合要求的值。');
}, true);
document.addEventListener('input', event => event.target.setCustomValidity?.(''));

function showMessage(title, fields = [], danger = false, confirmText = '确认') {
  const dialog = el['message-dialog'];
  el['message-title'].textContent = title;
  const inputs = fields.map(({ label, value, required }) => {
    const wrapper = create('label', 'wide');
    wrapper.textContent = label;
    const input = create('input');
    input.value = value || '';
    input.required = Boolean(required);
    input.autofocus = label === fields[0]?.label;
    wrapper.append(input);
    return { wrapper, input };
  });
  el['message-fields'].replaceChildren(...inputs.map(({ wrapper }) => wrapper));
  el['message-confirm'].textContent = confirmText;
  el['message-confirm'].className = danger ? 'danger-button' : 'primary-button';
  dialog.returnValue = 'cancel';
  return new Promise(resolve => {
    dialog.addEventListener('close', () => {
      resolve(dialog.returnValue === 'confirm' ? inputs.map(({ input }) => input.value.trim()) : null);
    }, { once: true });
    dialog.showModal();
    if (danger) dialog.querySelector('[value="cancel"]').focus();
  });
}

async function confirmDialog(title, danger = false) {
  return Boolean(await showMessage(title, [], danger));
}

async function promptDialog(label, value) {
  return (await showMessage(label, [{ label, value, required: true }]))?.[0];
}

function setLoading(active, message = '') {
  el['loading-text'].textContent = message;
  el.loading.classList.toggle('hidden', !active);
  document.querySelector('.workspace').inert = active;
}

function updateImportStep(index) {
  [...el['import-steps'].children].forEach((step, position) => {
    if (position === index) step.setAttribute('aria-current', 'step');
    else step.removeAttribute('aria-current');
  });
}

let toastTimer;
function toast(m,t='error'){el.toast.textContent=m;el.toast.className=`toast ${t}`;clearTimeout(toastTimer);toastTimer=setTimeout(()=>el.toast.className='toast hidden',5000)}
function query(){
  const searchField = el['search-field'].value;
  const keyword = el.keyword.value.trim();
  return{dynamicSort:state.dynamicSort,dynamicFilter:searchField && keyword ? {key:searchField,type:'text',op:'contains',value:keyword} : state.dynamicFilter,limit:state.size,offset:state.page*state.size,sortBy:state.sortBy,sortDirection:state.sortDirection,keyword:searchField ? null : keyword || null,customer:el['customer-filter'].value.trim()||null,unassigned:el['unassigned-filter'].checked,materialCode:el['material-code-filter'].value,specification:el['spec-filter'].value,purchaseOrder:el['purchase-filter'].value,product:el['product-filter'].value.trim()||null,dateFrom:el['date-from'].value||null,dateTo:el['date-to'].value||null,batchId:el['batch-filter'].value||null,quantityMin:el['quantity-min'].value===''?null:Number(el['quantity-min'].value),quantityMax:el['quantity-max'].value===''?null:Number(el['quantity-max'].value)}}
async function load(){const token=++state.token;try{const r=await window.desktopApp.items.list(query());if(token!==state.token)return;state.rows=r.rows;state.total=r.total;state.filtered=r.filtered;render()}catch(e){toast(errorMessage(e))}}
function render(){el['delivery-body'].closest('.data-table-wrap').classList.toggle('is-empty', !state.rows.length);document.querySelectorAll('th[data-sort]').forEach(th=>{th.setAttribute('aria-sort', th.dataset.sort===state.sortBy?(state.sortDirection==='asc'?'ascending':'descending'):'none')});el['total-count'].textContent=state.total.toLocaleString('zh-CN');el['filtered-count'].textContent=state.filtered.toLocaleString('zh-CN');el['selected-count'].textContent=t('selected', { count: state.selected.size });el['delete-selected'].disabled=!state.selected.size;const all=state.rows.length&&state.rows.every(r=>state.selected.has(r.id));el['select-page'].checked=Boolean(all);el['select-page'].indeterminate=!all&&state.rows.some(r=>state.selected.has(r.id));el['delivery-body'].innerHTML=state.rows.map(r=>`<tr data-id="${esc(r.id)}"><td class="check-col"><input class="row-check" type="checkbox" aria-label="选择此明细" ${state.selected.has(r.id)?'checked':''}></td><td>${esc(r.customer_name || '未分配')}</td><td>${esc(r.source_name)}</td><td>${esc(r.source_sheet)} / ${esc(r.source_row)}</td><td>${esc(displayDate(r.updated_at))}</td>${renderImportedColumns(r)}<td><button class="mini edit">编辑</button><button class="mini danger one-delete">删除</button></td></tr>`).join('')||`<tr><td colspan="${6 + importedColumns.length}" class="empty-cell">没有符合条件的送货明细</td></tr>`;const pages=Math.max(1,Math.ceil(state.filtered/state.size));el['page-label'].textContent=t('pages', { page: state.page + 1, total: pages });el['prev-page'].disabled=state.page===0;el['next-page'].disabled=state.page+1>=pages;el['selection-bar'].classList.toggle('hidden',!state.selected.size&&!state.filtered);el['page-selection-text'].textContent=t('selected', { count: state.selected.size });applyColumnLayout();void updateSelectionTotals()}
let timer;function changed(){clearTimeout(timer);state.page=0;timer=setTimeout(load,220)}
function initializeNavigation() {
  document.querySelectorAll("[data-message]").forEach(node => { node.textContent = t(node.dataset.message); });
  document.querySelectorAll('.nav-item').forEach(button => {
    button.onclick = () => {
      const page = button.dataset.page;
      document.querySelectorAll('.nav-item').forEach(item => {
        item.classList.toggle('active', item === button);
        if (item === button) item.setAttribute('aria-current', 'page');
        else item.removeAttribute('aria-current');
        el[item.dataset.page + '-page'].classList.toggle('hidden', item !== button);
      });
      window.scrollTo(0, 0);
      if (page === 'records') loadHistory();
      if (page === 'templates') loadCompanies();
      if (page === 'partners') loadPartners();
      if (page === 'settings') loadSettingsPage();
      if (page === 'database') loadDatabasePage();
    };
  });
}
['search-field','keyword','customer-filter','product-filter','date-from','date-to','batch-filter','quantity-min','quantity-max','unassigned-filter','material-code-filter','spec-filter','purchase-filter'].forEach(id=>el[id].addEventListener('input',changed));el['reset-filters'].onclick=()=>{['search-field','keyword','customer-filter','product-filter','date-from','date-to','quantity-min','quantity-max','material-code-filter','spec-filter','purchase-filter'].forEach(id=>el[id].value='');el['unassigned-filter'].checked=false;el['batch-filter'].value='';state.dynamicFilter=null;state.page=0;load()};el['toggle-filters'].onclick=()=>el['toggle-filters'].setAttribute('aria-expanded', String(!el.filters.classList.toggle('hidden')));el['page-size'].onchange=()=>{state.size=Number(el['page-size'].value);state.page=0;load()};el['prev-page'].onclick=()=>{state.page--;load()};el['next-page'].onclick=()=>{state.page++;load()};document.querySelectorAll('th[data-sort]').forEach(th=>th.onclick=()=>{const f=th.dataset.sort;state.sortDirection=state.sortBy===f&&state.sortDirection==='asc'?'desc':'asc';state.sortBy=f;state.dynamicSort=null;state.page=0;load()});
el['select-page'].onchange=()=>{state.rows.forEach(r=>el['select-page'].checked?state.selected.add(r.id):state.selected.delete(r.id));render()};el['clear-selection'].onclick=()=>{state.selected.clear();render()};el['select-filtered'].onclick=async()=>{try{let offset=0;while(offset<state.filtered){const r=await window.desktopApp.items.list({...query(),limit:200,offset});r.rows.forEach(x=>state.selected.add(x.id));offset+=r.rows.length;if(!r.rows.length)break}render();toast(`已选择全部 ${state.selected.size} 条筛选结果`,'success')}catch(e){toast(errorMessage(e))}};
el['delivery-body'].onclick=e=>{const tr=e.target.closest('tr[data-id]');if(!tr)return;const id=tr.dataset.id;if(e.target.classList.contains('row-check')){e.target.checked?state.selected.add(id):state.selected.delete(id);render();[...el['delivery-body'].querySelectorAll('.row-check')].find(box=>box.closest('tr').dataset.id===id)?.focus();return}if(e.target.classList.contains('edit'))return openEdit(state.rows.find(r=>r.id===id));if(e.target.classList.contains('one-delete'))return remove([id]);openDetail(id)};
const hiddenMasterColumns = new Set(JSON.parse(localStorage.getItem('hiddenMasterColumns') || '[]'));
const configuredDynamicFields = new Map();
const inferredDynamicFields = new Map();
const dynamicTypeLabels = { text: '文本', number: '数字', date: '日期', datetime: '日期时间', boolean: '布尔值' };
const currentNames = new Map();
const dynamicDisplayName = key => currentNames.get(key) || '未命名列';
const exportMasterButton = create('button', 'ghost-button');
exportMasterButton.textContent = '导出总表';
el['configure-columns'].after(exportMasterButton);
exportMasterButton.onclick = async () => {
  exportMasterButton.disabled = true;
  try {
    const result = await window.desktopApp.items.exportWorkbook();
    if (!result.canceled) toast(`已导出 ${result.records} 条记录 · ${result.sheets} 张工作表`, 'success');
  } catch (error) { toast(errorMessage(error)); }
  finally { exportMasterButton.disabled = false; }
};
function renderImportedColumns(row) {
  const values = new Map(row.metadata?.sourceColumns?.map(column => [column.key, column.display ?? column.value]));
  for (const [key, value] of Object.entries(row.metadata?.dynamicValues || {})) values.set(key, value);
  return importedColumns.map(([key, title]) =>
    `<td data-master="${esc(key)}">${esc(values.get(key.slice(7)))}</td>`).join('');
}

function applyColumnLayout() {
  document.querySelectorAll('[data-master]').forEach(cell => {
    cell.hidden = hiddenMasterColumns.has(cell.dataset.master);
    const width = configuredDynamicFields.get(cell.dataset.master.slice(7))?.width;
    if (cell.dataset.importedColumn !== undefined) cell.style.minWidth = width ? `${width}px` : '';
  });
}

const dynamicButton = create('button', 'ghost-button');
dynamicButton.id = 'dynamic-fields';
dynamicButton.textContent = '动态字段';
el['configure-columns'].after(dynamicButton);
const restoreOrder = create('button', 'ghost-button');
restoreOrder.textContent = '恢复原始顺序';
restoreOrder.onclick = () => {
  Object.assign(state, { sortBy: 'sourceOrder', sortDirection: 'asc', dynamicSort: null, page: 0 });
  load();
};
dynamicButton.after(restoreOrder);
dynamicButton.onclick = () => openDynamicFields([...state.selected]);

function openDynamicFields(ids, row = null) {
  if (!importedColumns.length) return toast('请先导入含有动态字段的总表。');
  const dialog = create('dialog');
  dialog.innerHTML = `<h2>动态字段</h2><div class="form-grid">
    <label>业务列<select data-column></select></label><label>类型<select data-type></select></label>
    <label>列宽（像素）<input data-width type="number" min="60" max="600"></label>
    <label>原始表头<input data-name readonly></label>
    <label>筛选条件<select data-operator><option value="">无</option><option value="equal">等于</option>
    <option value="contains">包含</option><option value="min">至少</option><option value="max">至多</option><option value="empty">空值</option></select></label>
    <label>筛选值<input data-filter></label><label>写入值<input data-value maxlength="10000"></label></div>
    <p>已选 ${ids.length} 条。清空写入值可设为空值。</p>
    <div class="dialog-actions"><button data-action="configure">保存列设置</button><button data-action="left">左移列</button><button data-action="right">右移列</button><button data-action="asc">升序</button><button data-action="desc">降序</button>
    <button data-action="filter">应用筛选</button><button data-action="edit" class="primary-button">写入所选记录</button><button data-action="close">关闭</button></div>`;
  const find = name => dialog.querySelector(`[data-${name}]`);
  const column = find('column'), type = find('type'), width = find('width'), value = find('value'), name = find('name');
  const candidates = row ? importedColumns.filter(([, key]) => row.metadata?.sourceColumns?.some(entry => entry.key === key)) : importedColumns;
  if (!candidates.length) return toast('此记录没有可编辑的动态字段。');
  for (const [, key] of candidates) column.add(new Option(dynamicDisplayName(key), key));
  for (const [key, label] of Object.entries(dynamicTypeLabels)) type.add(new Option(label, key));
  column.onchange = () => {
    const config = configuredDynamicFields.get(column.value);
    const known = inferredDynamicFields.get(column.value);
    const example = state.rows.flatMap(item => item.metadata?.sourceColumns || []).find(entry => entry.key === column.value && entry.value != null);
    type.value = config?.type || known || (example ? dynamicFields.infer(example) : 'text');
    width.value = config?.width || '';
    name.value = dynamicDisplayName(column.value);
    value.value = row ? dynamicFields.value(row.metadata, column.value) ?? '' : '';
  };
  column.onchange();
  dialog.querySelector('[data-action=edit]').disabled = !ids.length;
  dialog.onclick = async event => {
    const action = event.target.dataset.action;
    if (!action) return;
    const field = { key: column.value, type: type.value };
    try {
      if (action === 'close') return dialog.close();
      if (action === 'configure') {
        if (!width.checkValidity()) return width.reportValidity();
        const config = { type: field.type, width: Number(width.value) || null };
        const entries = new Map(configuredDynamicFields).set(field.key, config);
        await window.desktopApp.settings.set('internal.dynamicFields', Object.fromEntries(entries));
        configuredDynamicFields.set(field.key, config);
        column.selectedOptions[0].text = dynamicDisplayName(field.key);
        renderImportedHeadings();
        applyColumnLayout();
        return toast('列设置已保存。', 'success');
      }
      if (action === 'left' || action === 'right') {
        const index = importedColumns.findIndex(([, key]) => key === field.key);
        const next = index + (action === 'left' ? -1 : 1);
        if (next < 0 || next >= importedColumns.length) return;
        [importedColumns[index], importedColumns[next]] = [importedColumns[next], importedColumns[index]];
        localStorage.setItem('importedColumnOrder', JSON.stringify(importedColumns.map(([, key]) => key)));
        renderImportedHeadings();
        render();
        return;
      }
      if (action === 'edit') {
        event.target.disabled = true;
        try {
          await window.desktopApp.items.updateDynamicField({ ...field, ids, value: value.value });
          toast('动态字段已保存。', 'success');
        } finally {
          event.target.disabled = false;
        }
      }
      if (action === 'filter') {
        const op = find('operator').value;
        state.dynamicFilter = op ? { ...field, op, value: find('filter').value } : null;
      }
      if (action === 'asc' || action === 'desc') {
        state.dynamicSort = field;
        state.sortDirection = action;
      }
      dialog.close();
      state.page = 0;
      await load();
    } catch (error) { toast(errorMessage(error)); }
  };
  dialog.addEventListener('close', () => dialog.remove(), { once: true });
  document.body.append(dialog);
  dialog.showModal();
}
el['configure-columns'].onclick = () => {
  const dialog = document.createElement('dialog');
  dialog.innerHTML = '<h2>总表列布局</h2><div class="form-grid"></div><button data-reset>恢复默认列布局</button><button data-close>关闭</button>';
  const list = dialog.querySelector('.form-grid');
  [...importedColumns].forEach(([key, title]) => {
    const label = document.createElement('label'), checkbox = document.createElement('input');
    checkbox.type = 'checkbox'; checkbox.checked = !hiddenMasterColumns.has(key);
    checkbox.onchange = () => {
      checkbox.checked ? hiddenMasterColumns.delete(key) : hiddenMasterColumns.add(key);
      localStorage.setItem('hiddenMasterColumns', JSON.stringify([...hiddenMasterColumns]));
      applyColumnLayout();
    };
    label.append(checkbox, key.startsWith('import:') ? dynamicDisplayName(title) : title); list.append(label);
  });
  dialog.querySelector('[data-close]').onclick = () => dialog.close();
  dialog.querySelector('[data-reset]').onclick = () => {
    hiddenMasterColumns.clear(); localStorage.removeItem('hiddenMasterColumns');
    localStorage.removeItem('importedColumnOrder');
    document.querySelectorAll('.data-table th').forEach(cell => cell.style.width = '');
    void refreshBatchOptions(); dialog.close();
  };
  dialog.addEventListener('close', () => dialog.remove(), { once: true });
  document.body.append(dialog); dialog.showModal();
};
el['assign-customers'].onclick = async () => {
  try {
    const ids = [...state.selected], companies = (await window.desktopApp.companies.list({})).filter(company => company.is_active);
    const dialog = document.createElement('dialog');
    dialog.innerHTML = '<h2>分配客户</h2><form><label>客户公司 <select></select></label><div class="dialog-actions"><button type="button">取消</button><button class="primary-button">保存</button></div></form>';
    const select = dialog.querySelector('select');
    select.add(new Option('选择客户', '', true));
    select.add(new Option('设为未分配', 'unassigned'));
    companies.forEach(company => select.add(new Option(company.name, company.id)));
    dialog.querySelector('button[type=button]').onclick = () => dialog.close();
    dialog.querySelector('form').onsubmit = async event => {
      event.preventDefault();
      if (!select.value) return;
      try {
        await window.desktopApp.items.assignCustomers(ids, select.value === 'unassigned' ? null : select.value);
        dialog.close(); await load();
      } catch (error) { dialog.close(); toast(errorMessage(error)); }
    };
    dialog.addEventListener('close', () => dialog.remove(), { once: true });
    document.body.append(dialog); dialog.showModal();
  } catch (error) { toast(errorMessage(error)); }
};
el['show-selected'].onclick = async () => {
  try {
    const records = await window.desktopApp.items.selected([...state.selected]);
    const dialog = document.createElement('dialog');
    dialog.innerHTML = '<h2>已选产品</h2><div class="selected-records"></div><button>关闭</button>';
    const list = dialog.querySelector('div');
    list.innerHTML = records.map(row => `<p>${esc(row.metadata?.productSerial?.display ?? row.metadata?.productSerial?.value ?? '')} · ${esc(row.product_name)} · ${esc(row.customer_name || '未分配')}</p>`).join('');
    dialog.querySelector('button').onclick = () => dialog.close();
    dialog.addEventListener('close', () => dialog.remove(), { once: true });
    document.body.append(dialog); dialog.showModal();
  } catch (error) { toast(errorMessage(error)); }
};
let totalsToken = 0;
async function updateSelectionTotals() {
  for (const key of ['show-selected','assign-customers','clear-selection']) el[key].disabled = !state.selected.size;
  const token = ++totalsToken, output = el['selected-totals'];
  output.textContent = '';
  if (!state.selected.size) return;
  try {
    const records = await window.desktopApp.items.selected([...state.selected]);
    if (token !== totalsToken) return;
    const sums = new Map(), amounts = new Map();
    const add = (group, key, value) => {
      if (value != null && value !== '' && Number.isFinite(Number(value))) group.set(key, (group.get(key) || 0) + Number(value));
    };
    for (const row of records) {
      const data = { ...row.metadata?.masterData };
      for (const [key, source] of Object.entries(row.metadata?.semanticSources || {})) {
        if (Object.hasOwn(row.metadata?.dynamicValues || {}, source)) data[key] = row.metadata.dynamicValues[source];
      }
      add(sums, '净重', data.netWeight);
      add(sums, '毛重', data.grossWeight);
      add(sums, '张数', data.sheetCount);
      add(amounts, data.unit || row.unit || '未标单位', Object.hasOwn(data, 'quantity') ? data.quantity : row.quantity);
    }
    output.textContent = [...[...sums].map(([key,value]) => key + ' ' + displayNumber(value)),
      ...[...amounts].map(([unit,value]) => '数量 ' + displayNumber(value) + ' ' + unit)].join(' · ');
  } catch (error) { if (token === totalsToken) output.textContent = errorMessage(error); }
}
let editingRow;
function openEdit(r){if (r.metadata?.sourceColumns?.length) return openImportedRowEditor(r); editingRow=r; el['edit-dynamic-fields'].hidden = !r.metadata?.sourceColumns?.length;const master=r.metadata?.sourceProfile==='master';for(const key of ['edit-customer','edit-product','edit-quantity','edit-unit'])el[key].required=!master;el['master-editor'].innerHTML='';el['edit-id'].value=r.id;for(const [id,key] of [['edit-customer','customer_name'],['edit-customer-code','customer_code'],['edit-product','product_name'],['edit-product-code','product_code'],['edit-quantity','quantity'],['edit-unit','unit'],['edit-lot','lot_number'],['edit-date','delivery_date'],['edit-address','delivery_address']])el[id].value=r[key]??'';el['edit-error'].textContent='';el['edit-dialog'].showModal()}
function openImportedRowEditor(row) {
  const dialog = create('dialog');
  dialog.innerHTML = `<form><h2>编辑总表记录</h2><p data-serial></p><div class="form-grid"></div>
    <p data-error role="alert"></p><div class="dialog-actions"><button type="button">取消</button>
    <button class="primary-button" type="submit">保存</button></div></form>`;
  const serial = row.metadata.productSerial;
  dialog.querySelector('[data-serial]').textContent = `原始序号 ${serial?.display ?? serial?.value ?? row.source_row}`;
  const fields = [];
  for (const column of row.metadata.sourceColumns) {
    const label = create('label');
    label.textContent = dynamicDisplayName(column.key);
    const type = configuredDynamicFields.get(column.key)?.type || dynamicFields.infer(column);
    const control = create(type === 'boolean' ? 'select' : 'input');
    control.dataset.fieldKey = column.key;
    if (type === 'boolean') control.append(new Option('空白', ''), new Option('是', 'true'), new Option('否', 'false'));
    else {
      control.type = type === 'datetime' ? 'datetime-local' : type;
      if (type === 'number') control.step = 'any';
      if (type === 'datetime') control.step = '0.001';
    }
    const value = dynamicFields.value(row.metadata, column.key);
    const formatted = type === 'datetime' ? String(value ?? '').replace(/Z$/, '') : value ?? '';
    control.value = formatted;
    fields.push({ control, initial: control.value, key: column.key, type });
    label.append(control);
    dialog.querySelector('.form-grid').append(label);
  }
  dialog.querySelector('[type=button]').onclick = () => dialog.close();
  dialog.querySelector('form').onsubmit = async event => {
    event.preventDefault();
    const button = dialog.querySelector('[type=submit]');
    button.disabled = true;
    try {
      const changed = fields.filter(field => field.control.value !== field.initial)
        .map(({ key, type, control }) => ({ key, type, value: control.value }));
      if (changed.length) await window.desktopApp.items.updateDynamicField({ ids: [row.id], fields: changed });
      dialog.close();
      await load();
    } catch (error) { dialog.querySelector('[data-error]').textContent = errorMessage(error); }
    finally { button.disabled = false; }
  };
  dialog.addEventListener('close', () => dialog.remove(), { once: true });
  document.body.append(dialog);
  dialog.showModal();
}

const editDynamicButton = create('button', 'ghost-button');
editDynamicButton.type = 'button';
editDynamicButton.id = 'edit-dynamic-fields';
editDynamicButton.textContent = '编辑此行动态字段';
editDynamicButton.onclick = () => {
  el['edit-dialog'].close();
  openDynamicFields([editingRow.id], editingRow);
};
el['edit-dynamic-fields'] = editDynamicButton;
el['edit-error'].before(editDynamicButton);
function masterEditChanges(row) {
  if (row.metadata?.sourceProfile !== 'master') return {};
  const masterData = Object.fromEntries([...el['master-editor'].querySelectorAll('input')].map(input => [input.dataset.editMaster,input.value.trim() || null]));
  return { metadata: {...row.metadata, masterData}, productName:masterData.productName,
    quantity:masterData.quantity == null ? null : Number(masterData.quantity), unit:masterData.unit };
}
el['cancel-edit'].onclick=()=>el['edit-dialog'].close();el['edit-form'].onsubmit=async e=>{e.preventDefault();try{await window.desktopApp.items.update(el['edit-id'].value,{customerName:el['edit-customer'].value,customerCode:el['edit-customer-code'].value,productName:el['edit-product'].value,productCode:el['edit-product-code'].value,quantity:el['edit-quantity'].value===''?null:Number(el['edit-quantity'].value),unit:el['edit-unit'].value,lotNumber:el['edit-lot'].value,deliveryDate:el['edit-date'].value||null,deliveryAddress:el['edit-address'].value,...masterEditChanges(editingRow)});el['edit-dialog'].close();toast('送货明细已保存','success');load()}catch(err){el['edit-error'].textContent=errorMessage(err)}};
async function remove(ids){if(!await confirmDialog(`将 ${number(ids.length)} 条明细移入回收站？`, true))return;try{const r=await window.desktopApp.items.deleteMany(ids);ids.forEach(id=>state.selected.delete(id));toast(`已软删除 ${r.affected} 条记录`,'success');load()}catch(e){toast(errorMessage(e))}}el['delete-selected'].onclick=()=>remove([...state.selected]);
async function openDetail(id){try{const d=await window.desktopApp.items.detail(id);el['drawer-title'].textContent=d.product_name;const f=[['分配公司',d.customer_name || '未分配'],['原始文件',d.source_name],['来源工作表',d.source_sheet],['原始行号',d.source_row],['导入时间',displayDate(d.imported_at)],['修改时间',displayDate(d.updated_at)],...(d.metadata?.sourceColumns||[]).map(column=>[dynamicDisplayName(column.key),d.metadata?.dynamicValues && Object.hasOwn(d.metadata.dynamicValues,column.key) ? d.metadata.dynamicValues[column.key] : column.display ?? column.value])];el['drawer-content'].innerHTML=`<dl>${f.map(([k,v])=>`<dt>${esc(k)}</dt><dd>${esc(v)}</dd>`).join('')}</dl><h3>修改审计</h3>${d.audit.length?d.audit.map(a=>`<div class="audit"><strong>${esc(({update:t('edit'),delete:t('delete'),restore:t('restored')})[a.action] || '修改')}</strong><span>${esc(displayDate(a.created_at))} · ${esc(a.actor==='local-user'?t('localUser'):a.actor)}</span></div>`).join(''):'<p class="muted">暂无修改记录</p>'}`;el.drawer.showModal()}catch(e){toast(errorMessage(e))}}
el['close-drawer'].onclick=()=>el.drawer.close();
let importCompanies=[];
let importAnalysis=null,importSheet=0;
function renderImport(){el['import-empty'].classList.add('hidden');updateImportStep(1);const a=importAnalysis,s=a.sheets[importSheet];const options=(field)=>`<option value="">不导入 / 待确认</option>${s.headers.map((h,i)=>`<option value="${i}" ${s.mapping[field.key]===i?'selected':''}>${esc(h)} [${i+1}]</option>`).join('')}`;el['import-result'].classList.remove('hidden');el['import-result'].innerHTML=`<div class="card-heading"><div><h2>${esc(a.fileName)}</h2><p>共 ${a.totals.rows} 行 · 有效 ${a.totals.valid} · 无效 ${a.totals.invalid} · 重复 ${a.totals.duplicates}</p></div></div><div class="sheet-tabs">${a.sheets.map((x,i)=>`<button data-sheet="${i}" class="${i===importSheet?'active':''}">${esc(x.name)} · ${x.totalRows}</button>`).join('')}</div><p>识别到 ${s.fields.length} 个业务字段、${s.totalRows} 条产品记录。新增 ${s.fields.filter(f=>f.isNew).length} 个，已识别业务语义 ${s.fields.length-s.unrecognizedColumns.length} 个，自定义业务字段 ${s.unrecognizedColumns.length} 个。</p><details><summary>高级字段映射</summary><div class="mapping-grid">${a.fields.map(f=>`<label class="mapping-field"><span>${esc(field(f.key) || f.label)}${f.required&&!s.master?' *':''}</span><select data-field="${f.key}">${options(f)}</select></label>`).join('')}</div><div class="mapping-actions phase3-actions"><input id="mapping-rule-name" maxlength="100" placeholder="映射规则名称"><button id="save-mapping-rule" class="ghost-button">保存规则</button></div></details><h3>数据预览</h3><button id="import-excel-preview" class="ghost-button">打开工作簿预览</button><div class="table-scroll"><table><thead><tr><th>行</th>${s.fields.map(f=>`<th title="${f.header === '' ? '空白表头，按原始列位置区分' : f.semantics.length ? '' : '已识别为自定义业务字段'}">${esc(f.displayName)}</th>`).join('')}<th>状态</th></tr></thead><tbody>${s.preview.map(r=>`<tr class="${r.errors.length?'invalid-row':''}"><td>${r.rowNumber}</td>${r.normalized.metadata.sourceColumns.map(c=>`<td>${esc(c.display ?? c.value)}</td>`).join('')}<td>${r.errors.length?`${r.errors.length} 个问题`:'有效'}</td></tr>`).join('')}</tbody></table></div>${s.errorReport.length?`<h3>校验问题</h3><div class="error-list">${s.errorReport.slice(0,100).map(x=>`<div class="error-item"><strong>第 ${x.rowNumber} 行 · ${esc(field(x.field) || "整行")}</strong><span>${esc(importIssue(x.code))}</span></div>`).join('')}</div>`:''}<div class="import-footer"><label>未分配记录的客户 <select id="import-company"><option value="">保持未分配</option>${importCompanies.map(company=>`<option value="${esc(company.id)}">${esc(company.name)}</option>`).join('')}</select></label><p>${a.duplicateFile?'该文件曾经导入。确认后将再次完整导入有效记录。':`将写入 ${a.totals.valid} 条有效明细。`}</p><button id="confirm-import" class="primary-button" ${a.totals.valid===0||a.sheets.some(x=>x.totalRows&&x.missingRequired.length)?'disabled':''} >${a.duplicateFile?'再次导入':'确认导入'}</button></div>`}
el['select-file'].onclick=async()=>{try{const r=await window.desktopApp.excel.select();if(r.canceled)return;importAnalysis=r.analysis;importSheet=0;importCompanies=(await window.desktopApp.companies.list({})).filter(company=>company.is_active);renderImport()}catch(e){toast(errorMessage(e))}};
el['import-result'].onchange=async e=>{if(!e.target.dataset.field)return;const s=importAnalysis.sheets[importSheet],mapping={...s.mapping,[e.target.dataset.field]:e.target.value===''?null:Number(e.target.value)};try{importAnalysis=await window.desktopApp.excel.updateMapping(importAnalysis.sessionId,s.name,mapping);renderImport()}catch(err){toast(errorMessage(err))}};
el['import-result'].onclick=async e=>{const sheet=e.target.dataset.sheet;if(sheet!==undefined){importSheet=Number(sheet);return renderImport()}if(e.target.id==='import-excel-preview')return openExcelPreview('import',importAnalysis.sessionId);if(e.target.id==='save-mapping-rule'){const name=document.querySelector('#mapping-rule-name').value.trim();if(!name)return toast('请输入映射规则名称');try{await window.desktopApp.excel.saveMapping(importAnalysis.sessionId,importAnalysis.sheets[importSheet].name,name);toast('映射规则已保存','success')}catch(err){toast(errorMessage(err))}}if(e.target.id==='confirm-import'){try{const previous=importAnalysis.replacing;if(previous&&!await confirmDialog(`确认覆盖当前总表的 ${previous.rows} 条记录及 ${previous.fields} 个字段？当前总表中的手动编辑及删除结果将被新文件内容替换。`,true))return;const x=await window.desktopApp.excel.confirmImport(importAnalysis.sessionId, importAnalysis.duplicateFile, document.querySelector('#import-company').value || null);toast(`成功导入 ${x.importedRows} 条`+(x.invalidTemplates ? ` · ${x.invalidTemplates} 份模板的数据来源已不存在，请重新选择` : ''),'success');state.selected.clear();Object.assign(state,{page:0,sortBy:'sourceOrder',sortDirection:'asc',dynamicSort:null,dynamicFilter:null});importAnalysis=null;updateImportStep(2);el['import-empty'].classList.remove('hidden');el['import-result'].classList.add('hidden');await reloadMaster()}catch(err){toast(errorMessage(err))}}};
const baseRender=render;render=function(){baseRender();el['generate-note'].disabled=!state.selected.size;el['generate-labels'].disabled=!state.selected.size};
let noteItems = [];
el['generate-note'].onclick = async () => {
  if (!state.selected.size) return;
  try {
    noteItems = await window.desktopApp.items.selected([...state.selected]);
    if (noteItems.length !== state.selected.size) throw new Error('选中记录已变更，请刷新后重试。');
    el['note-item-count'].textContent = noteItems.length;
    el['note-date'].value = new Intl.DateTimeFormat('sv-SE').format(new Date());
    el['note-error'].textContent = '';
    await populateGeneratorTemplates('delivery_note');
    el['note-dialog'].showModal();
  } catch (error) { toast(errorMessage(error)); }
};
el['cancel-note'].onclick = () => el['note-dialog'].close();
el['note-form'].onsubmit = event => previewGeneration(event, 'note');
function readBusinessParameters(prefix) {
  const inputs = [...document.querySelectorAll(`#${prefix}-business [data-param]`)];
  const common = {}, perItem = {};
  for (const input of inputs) {
    const value = input.value.trim();
    if (!value) continue;
    if (input.dataset.item) (perItem[input.dataset.item] ??= {})[input.dataset.param] = value;
    else common[input.dataset.param] = value;
  }
  return { common, perItem };
}

const businessRequests = {};
async function showBusinessParameters(prefix, versionId) {
  const form = el[prefix + '-form'];
  const request = businessRequests[prefix] = Symbol();
  let section = form.querySelector('#' + prefix + '-business');
  if (!section) {
    section = create('section');
    section.id = prefix + '-business';
    form.querySelector('.template-generator-selects').after(section);
  }
  const submit = form.querySelector('.dialog-actions .primary-button');
  submit.disabled = true;
  section.textContent = versionId ? '正在核对自动填充字段…' : '请先选择公司和模板。';
  if (!versionId) return;
  const { matched, missing } = await window.desktopApp.excel.businessParameters(versionId, [...state.selected]);
  if (businessRequests[prefix] !== request) return;
  section.replaceChildren();
  const status = create('p', 'muted');
  status.textContent = missing.length ? `已自动匹配 ${matched} 个字段。${missing.length} 个字段存在缺项。` : '已自动读取模板业务字段，无需手动填写。';
  section.append(status);
  if (missing.length) {
    const details = create('details');
    details.open = missing.some(field => field.required);
    const summary = create('summary');
    summary.textContent = '查看缺失字段';
    details.append(summary);
    for (const field of missing) {
      const description = create('p');
      description.textContent = `${field.name} · ${field.products.length} 条 · 序号 ${field.products.map(product => product.serial).join('、')} · 来源 ${field.source} · ${field.required ? '必填' : '可留空'}`;
      details.append(description);
      if (!field.required || field.allowManual === false) continue;
      for (const product of field.products) {
        const label = create('label');
        label.textContent = field.name + ' · 序号 ' + product.serial;
        const input = create('input');
        input.dataset.param = field.key;
        input.dataset.item = product.id;
        input.required = true;
        input.maxLength = 1000;
        label.append(input);
        details.append(label);
      }
    }
    section.append(details);
  }
  submit.disabled = false;
}
let generatedHistory = [];
async function loadHistory() {
  try {
    const loadPages = async service => {
      const rows = [];
      for (let offset = 0; ; offset += 200) {
        const page = await service.history({ limit: 200, offset });
        rows.push(...page);
        if (page.length < 200) return rows;
      }
    };
    const [notes, labels] = await Promise.all([loadPages(window.desktopApp.notes), loadPages(window.desktopApp.labels)]);
    generatedHistory = [...notes.map(row => ({ ...row, kind: 'note' })), ...labels.map(row => ({ ...row, kind: 'label' }))]
      .sort((a, b) => String(b.created_at).localeCompare(String(a.created_at)));
    renderHistory();
  } catch (error) { toast(errorMessage(error)); }
}
function renderHistory() {
  const includes = (value, id) => String(value || '').toLowerCase().includes(el[id].value.trim().toLowerCase());
  const rows = generatedHistory.filter(row => (!el['history-kind'].value || row.kind === el['history-kind'].value)
    && includes(row.company_name || row.customer_name, 'history-company') && includes(row.template_name, 'history-template')
    && includes(row.created_at, 'history-date'));
  el['history-list'].innerHTML = rows.map(row => `<div class="history-row"><div><strong>${esc(row.note_number || row.template_name || '标签')}</strong><span>${row.kind === 'note' ? '送货单' : '标签'} · ${esc(row.company_name || row.customer_name)} · ${esc(row.template_name)} · ${esc(displayDate(row.created_at))}</span></div><div><button class="ghost-button" data-action="preview" data-kind="${row.kind}" data-id="${esc(row.id)}">预览</button><button class="ghost-button" data-action="export" data-kind="${row.kind}" data-id="${esc(row.id)}" data-name="${esc(row.note_number || row.template_name || '标签')}">重新导出</button></div></div>`).join('') || '<p class="muted">没有符合条件的生成记录</p>';
}
for (const id of ['history-kind', 'history-company', 'history-template', 'history-date']) el[id].oninput = renderHistory;
el['refresh-history'].onclick = loadHistory;
el['history-list'].onclick = async event => {
  const { action, kind, id, name } = event.target.dataset;
  if (action === 'preview') return openExcelPreview(kind + '-history', id);
  if (action !== 'export') return;
  try {
    const result = await window.desktopApp[kind === 'note' ? 'notes' : 'labels'].reExport(id, name);
    if (!result.canceled) toast('已重新导出 · ' + result.path, 'success');
  } catch (error) { toast(errorMessage(error)); }
};

let masterRequest = 0;
async function refreshBatchOptions() {
  const token = ++masterRequest;
  const [master, settings] = await Promise.all([window.desktopApp.database.currentMaster(), window.desktopApp.settings.list()]);
  if (token !== masterRequest) return;
  const select = el['batch-filter'];
  select.replaceChildren(new Option('当前批次', ''));
  if (master.id) select.add(new Option(master.name + ' · ' + displayDate(master.createdAt).split(' ')[0], master.id));
  const search = el['search-field'];
  search.replaceChildren(new Option('全部字段', ''));
  currentNames.clear();
  configuredDynamicFields.clear();
  inferredDynamicFields.clear();
  importedColumns = master.fields.map(f => {
    currentNames.set(f.key, f.displayName);
    inferredDynamicFields.set(f.key, f.type === 'mixed' ? 'text' : f.type);
    const config = settings['internal.dynamicFields'];
    if (config && Object.hasOwn(config, f.key)) configuredDynamicFields.set(f.key, config[f.key]);
    search.add(new Option(f.displayName, f.key));
    return ['import:' + f.key, f.key];
  });
  for (const key of hiddenMasterColumns) {
    if (key.startsWith('import:') && !currentNames.has(key.slice(7))) hiddenMasterColumns.delete(key);
  }
  localStorage.setItem('hiddenMasterColumns', JSON.stringify([...hiddenMasterColumns]));
  for (const id of ['material-code-filter','spec-filter','purchase-filter','product-filter','date-from','date-to','quantity-min','quantity-max']) {
    el[id].closest('label').hidden = Boolean(master.id);
  }
  renderImportedHeadings();
  render();
}

async function reloadMaster(resetCompany = false) {
  clearTimeout(timer);
  state.token++;
  state.selected.clear();
  Object.assign(state, { rows: [], page: 0, total: 0, filtered: 0, dynamicSort: null, dynamicFilter: null, sortBy: 'sourceOrder', sortDirection: 'asc' });
  el.keyword.value = '';
  for (const input of el.filters.querySelectorAll('input')) { input.value = ''; input.checked = false; }
  const previous = templateState.template?.id;
  el['import-result'].replaceChildren();
  templateState.template = templateState.analysis = null;
  el['template-config'].replaceChildren();
  if (resetCompany) {
    el['recycle-backup'].textContent = '';
    templateState.company = null;
    el['template-list'].replaceChildren();
    importAnalysis = null;
    el['import-result'].classList.add('hidden');
    el['import-empty'].classList.remove('hidden');
  }
  await refreshBatchOptions();
  await load();
  if (!resetCompany && previous) await selectTemplate(previous);
}

function renderImportedHeadings() {
  const actionHeader = el['delivery-body'].closest('table').querySelector('thead tr').lastElementChild;
  actionHeader.parentElement.querySelectorAll('[data-imported-column]').forEach(cell => cell.remove());
  for (const [key, name] of importedColumns) {
    const heading = document.createElement('th');
    heading.scope = 'col';
    heading.dataset.master = key;
    heading.dataset.importedColumn = '';
    heading.textContent = dynamicDisplayName(name);
    actionHeader.before(heading);
  }
}
async function refreshDatabaseStatus() {
  const health = await window.desktopApp.database.health();
  el['database-status'].textContent = t(health.ok ? 'databaseHealthy' : 'databaseUnhealthy', { version: health.schemaVersion });
}
Promise.all([refreshDatabaseStatus(), refreshBatchOptions()]).catch(error => {
  el['database-status'].textContent = '本地数据库 · 需检查';
  toast(errorMessage(error));
});
load();
async function loadPartySuggestions() {
  try {
    const senders = await window.desktopApp.notes.parties('sender');
    const list = create('datalist');
    list.id = 'sender-parties';
    document.body.append(list);
    el['sender-name'].setAttribute('list', list.id);
    list.innerHTML = senders.map(x => `<option value="${esc(x.name)}">${esc(x.contact || '')}</option>`).join('');
  } catch (e) { console.warn('Unable to load senders', e); }
}
loadPartySuggestions();
el['generate-labels'].onclick = async () => {
  if (!state.selected.size) return;
  try {
    await populateGeneratorTemplates('label');
    el['label-count'].value = state.selected.size;
    el['label-error'].textContent = '';
    el['label-dialog'].showModal();
  } catch (error) { toast(errorMessage(error)); }
};
el['cancel-label'].onclick = () => el['label-dialog'].close();
el['label-form'].onsubmit = event => previewGeneration(event, 'label');

async function previewGeneration(event, kind) {
  event.preventDefault();
  const form = event.currentTarget;
  const submit = form.querySelector('.dialog-actions .primary-button');
  if (submit.disabled) return;
  const dialog = el[kind + '-dialog'];
  const errorBox = el[kind + '-error'];
  const selectors = form.querySelectorAll('.template-generator-selects select');
  const [company, version] = selectors;
  const isLabel = kind === 'label';
  const service = window.desktopApp[isLabel ? 'labels' : 'notes'];
  let reopen = true;
  submit.disabled = true;
  selectors.forEach(select => { select.disabled = true; });
  errorBox.textContent = '';
  try {
    const parameters = isLabel ? applicationSettings.labelDefaults : {
      deliveryDate: el['note-date'].value, deliveryAddress: el['note-address'].value,
      recipientName: el['recipient-name'].value, recipientContact: el['recipient-contact'].value,
      senderName: el['sender-name'].value,
      senderContact: el['sender-contact'].value
    };
    const result = await service.prepare({ ...parameters, itemIds: [...state.selected], companyId: company.value,
      templateVersionId: version.value, business: readBusinessParameters(kind), partners: form.readPartnerSelections?.() });
    if (!dialog.open) return;
    const exportWorkbook = async () => {
      try {
        const name = isLabel ? '标签-' + new Intl.DateTimeFormat('sv-SE').format(new Date()) : result.preview.noteNumber;
        const saved = await service.export(result.sessionId, name);
        if (saved.canceled) return;
        reopen = false;
        state.selected.clear();
        render();
        toast('文件已保存 · ' + saved.path, 'success');
        void loadHistory();
        await openExcelPreview(kind + '-history', isLabel ? saved.batch.id : saved.note.id);
      } catch (error) { toast(errorMessage(error)); }
    };
    dialog.close();
    workbookDialog.addEventListener('close', () => { if (reopen) dialog.showModal(); }, { once: true });
    await openExcelPreview(kind, result.sessionId, exportWorkbook, null,
      isLabel ? result.preview.labels.map(label => label.qrContent) : []);
  } catch (error) { errorBox.textContent = errorMessage(error); }
  finally {
    submit.disabled = false;
    selectors.forEach(select => { select.disabled = false; });
  }
}
const templateState={companies:[],company:null,templates:[],template:null,analysis:null};
function initializeTemplateWorkspace(){const page=create('section','hidden template-workspace');page.id='templates-page';page.innerHTML=`<div class="page-heading"><div><h1>公司与模板</h1><p>管理公司、Excel 模板、字段映射及不可变版本。</p></div></div><div class="template-layout"><section class="template-pane"><div class="template-pane-head"><h2>公司</h2><button id="create-company" class="mini">创建</button></div><div class="template-config"><input id="company-search" aria-label="搜索公司" placeholder="搜索公司"></div><div id="company-list"></div></section><section class="template-pane"><div class="template-pane-head"><h2>模板</h2><button id="import-template" class="mini">导入</button></div><div class="template-config"><select id="import-kind" aria-label="模板类型"><option value="delivery_note">送货单</option><option value="label">标签</option></select></div><div id="template-list"></div></section><section class="template-pane"><div class="template-pane-head"><h2>预览与字段配置</h2><button id="save-template-mapping" class="mini">保存新版本</button></div><div id="template-config" class="template-config"><p class="muted">请选择公司与模板，或导入 .xlsx 模板。</p></div></section></div>`;document.querySelector('.content').append(page);Object.assign(el,Object.fromEntries([...page.querySelectorAll('[id]')].map(x=>[x.id,x])));el['create-company'].onclick=createCompany;el['company-search'].oninput=()=>loadCompanies(el['company-search'].value);el['import-template'].onclick=importTemplate;el['save-template-mapping'].onclick=saveMapping}
async function loadCompanies(keyword=''){try{templateState.companies=await window.desktopApp.companies.list({keyword});el['company-list'].innerHTML=templateState.companies.map(x=>`<div class="company-row ${templateState.company?.id===x.id?'active':''}" data-company="${esc(x.id)}"><button type="button" class="row-select">${esc(x.name)}</button><span>${esc(x.contact)}</span><div><button class="mini edit-company">编辑</button><button class="mini delete-company">删除</button></div></div>`).join('')||'<p class="template-config muted">暂无公司</p>';el['company-list'].onclick=async e=>{const row=e.target.closest('[data-company]');if(!row)return;if(e.target.classList.contains('edit-company'))return editCompany(row.dataset.company);if(e.target.classList.contains('delete-company')){try{if (!await confirmDialog('删除公司？该公司将从公司和模板选择中移除。关联模板及版本、历史送货单、历史标签和总表产品均保留。可在数据库管理的回收站恢复。', true)) return;
      await window.desktopApp.companies.delete(row.dataset.company);
      if (templateState.company?.id === row.dataset.company) {
        templateState.company = templateState.template = templateState.analysis = null;
        el['template-list'].replaceChildren();
        el['template-config'].replaceChildren();
      }
      return loadCompanies(keyword)}catch(error){toast(errorMessage(error))}}selectCompany(row.dataset.company).catch(error=>toast(errorMessage(error)))}}catch(e){toast(errorMessage(e))}}
async function saveCompany(company) {
  const values = await showMessage(company ? '编辑公司' : '创建公司', [
    { label: '公司名称', value: company?.name, required: true },
    { label: '公司地址（可选）', value: company?.address },
    { label: '联系人（可选）', value: company?.contact }
  ]);
  if (!values) return;
  const [name, address, contact] = values;
  try {
    const saved = await window.desktopApp.companies.save({
      ...(company && { id: company.id, isActive: Boolean(company.is_active) }), name, address, contact
    });
    await loadCompanies();
    await selectCompany(saved.id);
  } catch (error) { toast(errorMessage(error)); }
}
const createCompany = () => saveCompany();
const editCompany = id => saveCompany(templateState.companies.find(company => company.id === id));
async function selectCompany(id){if(templateState.company?.id!==id){templateState.template=null;templateState.analysis=null;el['template-config'].innerHTML='<p class="muted">请选择模板查看版本和字段映射。</p>';}templateState.company=templateState.companies.find(x=>x.id===id);await loadCompanies(el['company-search'].value);await loadTemplates()}
async function loadTemplates(){if(!templateState.company)return;templateState.templates=await window.desktopApp.templateManager.list(templateState.company.id);el['template-list'].innerHTML=templateState.templates.filter(x=>x.is_active).map(x=>`<div class="template-row ${templateState.template?.id===x.id?'active':''}" data-template="${esc(x.id)}"><button type="button" class="row-select">${esc(x.name)}</button><span>${x.kind==='delivery_note'?'送货单':'标签'} · v${x.current_version} · ${x.is_active?'可用':'已删除'}</span></div>`).join('')||'<p class="template-config muted">暂无模板</p>';el['template-list'].onclick=e=>{const row=e.target.closest('[data-template]');if(row)selectTemplate(row.dataset.template).catch(error=>toast(errorMessage(error)))}}
async function importTemplate(){if(!templateState.company)return toast('请先选择或创建公司');try{const result=await window.desktopApp.templateManager.importSelect(el['import-kind'].value);if(result.canceled)return;templateState.analysis=result.analysis;renderTemplateAnalysis(result.analysis)}catch(e){toast(errorMessage(e))}}
async function replaceCurrentTemplate() {
  const template = templateState.template;
  const current = template.versions.find(version => version.id === template.current_version_id);
  try {
    const result = await window.desktopApp.templateManager.importSelect(template.kind);
    if (result.canceled || templateState.template?.id !== template.id) return;
    const upload = result.analysis;
    const mapping = structuredClone(upload.mapping);
    const compatible = mapping.profile && current.mapping.profile === mapping.profile;
    if (compatible) {
      const fields = new Set(upload.analysis.profileFields);
      for (const property of ['sources', 'transforms', 'defaults', 'bindings']) {
        mapping[property] = { ...mapping[property], ...Object.fromEntries(
          Object.entries(current.mapping[property] || {}).filter(([key]) => fields.has(key))
        ) };
      }
      if (current.mapping.qrFields && mapping.qrEnabled) mapping.qrFields = [...current.mapping.qrFields];
      if (current.mapping.required) mapping.required = current.mapping.required.filter(key => fields.has(key));
    }
    const pane = el['template-config'];
    pane.innerHTML = `<h3>更新 ${esc(template.name)}</h3><p>新版文件 ${esc(upload.sourceName)}</p>
      <p>${compatible ? '已复用识别到的客户字段来源，请确认新版位置及二维码区域。' : '请逐项确认新版值区域及数据来源。'}</p>
      <div data-editor></div><div class="dialog-actions"><button data-cancel>取消</button>
      <button class="primary-button" data-save>确认并保存新版</button></div>`;
    pane.querySelector('[data-editor]').append(createTemplateEditor(mapping, template.kind, upload.analysis,
      { kind: 'template-import', id: upload.sessionId }));
    pane.querySelector('[data-cancel]').onclick = () => selectTemplate(template.id).catch(error => toast(errorMessage(error)));
    pane.querySelector('[data-save]').onclick = async event => {
      event.target.disabled = true;
      try {
        await window.desktopApp.templateManager.saveImport({
          sessionId: upload.sessionId, companyId: template.company_id, templateId: template.id,
          name: template.name, mapping: parseMapping()
        });
        await selectTemplate(template.id);
        toast('新版模板已保存', 'success');
      } catch (error) { toast(errorMessage(error)); }
      finally { event.target.disabled = false; }
    };
  } catch (error) { toast(errorMessage(error)); }
}
function renderTemplateAnalysis(a){const data=a.analysis,warning=data.warnings.map((x)=>`<div class="notice">${esc(templateWarning(x))}</div>`).join('');el['template-config'].innerHTML=`<div class="template-actions"><button id="confirm-template-import" class="primary-button">保存模板</button></div><h3>${esc(a.sourceName)} · ${esc(data.sheetName)}</h3>${warning}<p>${data.rowCount} 行 · ${data.columnCount} 列 · ${data.merges.length} 个合并区域 · ${data.imageCount} 张图片</p><div class="cell-preview"><table><tbody>${data.cells.slice(0,100).map(x=>`<tr><th>${esc(x.address)}</th><td>${esc(x.value)}</td><td>${esc(x.master)}</td></tr>`).join('')}</tbody></table></div><div data-editor></div>`;el['template-config'].querySelector('[data-editor]').append(createTemplateEditor(a.mapping,a.kind,a.analysis,{kind:'template-import',id:a.sessionId}));el['template-config'].querySelector('#confirm-template-import').onclick=async()=>{const name=await promptDialog('模板名称',a.sourceName.replace(/\.xlsx$/i,''));if(!name)return;try{const saved=await window.desktopApp.templateManager.saveImport({sessionId:a.sessionId,companyId:templateState.company.id,name,mapping:parseMapping()});templateState.analysis=null;await loadTemplates();await selectTemplate(saved.id);toast('模板已保存','success')}catch(e){toast(errorMessage(e))}}}
async function selectTemplate(id){templateState.template=await window.desktopApp.templateManager.get(id);await loadTemplates();const t=templateState.template,current=t.versions.find(x=>x.id===t.current_version_id);el['template-config'].innerHTML=`<div class="template-actions"><button id="set-template-default" class="primary-button">设为默认</button><button id="replace-template" class="ghost-button">更新模板文件</button><button id="toggle-template" class="ghost-button">${t.is_active?'删除模板':'恢复模板'}</button></div><h3>${esc(t.name)} · ${t.kind==='delivery_note'?'送货单':'标签'}</h3><p>当前版本 v${current.version} · ${esc(current.source_name)}</p><div data-editor></div><h3>版本历史</h3>${t.versions.map(v=>`<div class="history-row"><span>v${v.version} · ${esc(displayDate(v.created_at))}</span><button class="mini preview-version" data-version="${v.id}">预览模板</button><button class="mini restore-version" data-version="${v.id}">恢复为新版本</button></div>`).join('')}`;el['template-config'].querySelector('[data-editor]').append(createTemplateEditor(current.mapping,t.kind,current.analysis,{kind:'template',id:current.id}));el['template-config'].querySelector('#set-template-default').onclick=()=>window.desktopApp.templateManager.setDefault(t.company_id,t.kind,t.id).then(company=>{if(templateState.company?.id===company.id)templateState.company=company;toast('默认模板已更新','success')}).catch(e=>toast(errorMessage(e)));el['template-config'].querySelector('#replace-template').onclick=replaceCurrentTemplate;el['template-config'].querySelector('#toggle-template').onclick=async()=>{try {
  const company = templateState.company;
  const isDefault = [company.default_label_template_id, company.default_delivery_template_id].includes(t.id);
  if (t.is_active && !await confirmDialog(`删除 ${company.name} 的${t.kind === 'label' ? '标签' : '送货单'}模板「${t.name}」v${current.version}？默认模板 ${isDefault ? '是' : '否'}，关联历史文件 ${t.has_history ? '有' : '无'}。`, true)) return;
  await window.desktopApp.templateManager.setActive(t.id, !t.is_active);
  templateState.template = null;
  el['template-config'].textContent = '请选择模板查看版本和字段映射。';
  await loadTemplates();
} catch (error) { toast(errorMessage(error)); }};el['template-config'].onclick=e=>{if(e.target.classList.contains('preview-version'))return openExcelPreview('template',e.target.dataset.version);if(e.target.classList.contains('restore-version'))window.desktopApp.templateManager.restore(t.id,e.target.dataset.version).then(()=>selectTemplate(t.id)).catch(err=>toast(errorMessage(err)))}}
async function saveMapping(){if(!templateState.template)return toast('请选择模板');try{await window.desktopApp.templateManager.saveMapping({templateId:templateState.template.id,mapping:parseMapping()});await selectTemplate(templateState.template.id);toast('映射已保存为新版本','success')}catch(e){toast(errorMessage(e))}}
async function identifyBusinessDocument() {
  businessImportButton.disabled = true;
  try {
    const result = await window.desktopApp.excel.analyzeBusiness();
    if (result.canceled) return;
    const dialog = create('dialog');
    dialog.innerHTML = `<h2>确认业务模板版本</h2><label>匹配的公司与模板<select aria-label="匹配的公司与模板"></select></label>
      <div class="dialog-actions"><button data-close>取消</button><button class="primary-button" data-select-version>查看导入预览</button></div>`;
    const select = dialog.querySelector('select');
    if (result.choices.length > 1) select.add(new Option('请选择匹配的版本', ''));
    for (const choice of result.choices) {
      const kind = choice.kind === 'label' ? '标签' : '送货单';
      select.add(new Option(`${choice.companyName} · ${kind} · ${choice.templateName} · v${choice.version}`, choice.id));
    }
    const next = dialog.querySelector('[data-select-version]');
    const update = () => { next.disabled = !select.value; };
    select.onchange = update;
    update();
    dialog.querySelector('[data-close]').onclick = () => dialog.close();
    next.onclick = async () => {
      next.disabled = true;
      try {
        const preview = await window.desktopApp.excel.chooseBusinessVersion(result.id, select.value);
        dialog.close();
        await importBusinessDocument(select.value, preview);
      } catch (error) {
        update();
        toast(errorMessage(error));
      }
    };
    dialog.addEventListener('close', () => dialog.remove(), { once: true });
    document.body.append(dialog);
    dialog.showModal();
  } catch (error) {
    toast(errorMessage(error));
  } finally {
    businessImportButton.disabled = false;
  }
}

async function importBusinessDocument(versionId, resolved = null) {
  try {
    const result = resolved || await window.desktopApp.excel.analyzeBusiness(versionId);
    if (result.canceled) return;
    const dialog = create('dialog');
    const columns = Object.keys(result.preview[0].values);
    dialog.innerHTML = `<h2>业务导入预览</h2><p>${result.count} 条记录 · ${result.warningCount} 条提示</p>
      <div class="table-scroll"><table><thead><tr><th>来源行</th>${columns.map(key => `<th>${esc(key.startsWith('import:') ? key.slice(7) : field(key) || '模板字段')}</th>`).join('')}
      <th>二维码</th></tr></thead><tbody>${result.preview.map(row => `<tr><td>${row.row}</td>${columns.map(key => `<td>${esc(row.values[key])}</td>`).join('')}<td>${row.qr ? '已解码' : '无可读内容'}</td></tr>`).join('')}</tbody></table></div>
      <ul>${result.warnings.map(warning => `<li>第 ${warning.row} 行 · ${esc(warning.message)}</li>`).join('')}</ul>
      ${result.duplicate ? '<p>此文件已导入过，再次导入将保留所有记录。</p>' : ''}
      ${result.duplicate || result.warningCount ? '<label><input type="checkbox">我已核对导入提示</label>' : ''}
      <div class="dialog-actions"><button data-close>取消</button><button class="primary-button" data-confirm>写入总表</button></div>`;
    const confirm = dialog.querySelector('[data-confirm]');
    const acknowledge = dialog.querySelector('input[type=checkbox]');
    if (acknowledge) {
      confirm.disabled = true;
      acknowledge.onchange = () => { confirm.disabled = !acknowledge.checked; };
    }
    dialog.querySelector('[data-close]').onclick = () => dialog.close();
    confirm.onclick = async () => {
      confirm.disabled = true;
      try {
        const saved = await window.desktopApp.excel.confirmBusiness(result.id, Boolean(acknowledge?.checked));
        dialog.close();
        await refreshBatchOptions();
        await load();
        toast(`已导入 ${saved.importedRows} 条业务记录。`, 'success');
      } catch (error) {
        confirm.disabled = false;
        toast(errorMessage(error));
      }
    };
    dialog.addEventListener('close', () => dialog.remove(), { once: true });
    document.body.append(dialog);
    dialog.showModal();
  } catch (error) { toast(errorMessage(error)); }
}
initializeTemplateWorkspace();el['templates-page']=document.querySelector('#templates-page');
async function populateGeneratorTemplates(kind) {
  const prefix = kind === 'label' ? 'label' : 'note';
  const companies = (await window.desktopApp.companies.list({})).filter(company => company.is_active);
  const settings = applicationSettings = await window.desktopApp.settings.list();
  let companySelect = document.querySelector(`#${prefix}-company-select`);
  let versionSelect = document.querySelector(`#${prefix}-version-select`);
  if (!companySelect) {
    const holder = create('div', 'form-grid template-generator-selects');
    holder.innerHTML = `<label>收货单位<select id="${prefix}-company-select"></select></label><label>模板<select id="${prefix}-version-select"></select></label>`;
    el[`${prefix}-form`].querySelector(prefix === 'note' ? 'details' : '.form-grid').before(holder);
    companySelect = holder.querySelector(`#${prefix}-company-select`);
    versionSelect = holder.querySelector(`#${prefix}-version-select`);
  }
  const updatePartners = createGenerationPartnerSelectors(await window.desktopApp.partners.list({}), companySelect, companies, prefix);
  versionSelect.onchange = () => showBusinessParameters(prefix, versionSelect.value).catch(error => toast(errorMessage(error)));
  companySelect.onchange = async () => {
    try {
      const company = companies.find(entry => entry.id === companySelect.value);
      const current = companySelect.value;
      if (prefix === 'note') {
        el['recipient-name'].value = company?.name || '';
      }
      const loading = updatePartners();
      await showBusinessParameters(prefix, null);
      if (current !== companySelect.value || !await fillTemplateVersions(kind, companySelect, versionSelect, company)) return;
      await loading;
      if (current !== companySelect.value) return;
      await showBusinessParameters(prefix, versionSelect.value);
    } catch (error) {
      toast(errorMessage(error));
    }
  };
  companySelect.replaceChildren(new Option('请选择公司', ''), ...companies.map(company => new Option(company.name, company.id)));
  const selectedRows = state.selected.size ? await window.desktopApp.items.selected([...state.selected]) : [];
  const names = new Set(selectedRows.map(row => row.customer_name).filter(Boolean));
  const assigned = names.size === 1 ? companies.find(company => names.has(company.name)) : null;
  const company = assigned || companies.find(entry => entry.id === settings.defaultCompanyId);
  companySelect.value = company?.id || '';

  await companySelect.onchange();
}

async function fillTemplateVersions(kind, companySelect, versionSelect, company) {
  const companyId = companySelect.value;
  versionSelect.replaceChildren(new Option('请选择模板', ''));
  if (!company) return true;
  const templates = (await window.desktopApp.templateManager.list(companyId, kind)).filter(template => template.is_active);
  if (companySelect.value !== companyId) return false;
  for (const template of templates) versionSelect.add(new Option(`${template.name} · v${template.current_version}`, template.current_version_id));
  const defaultId = kind === 'label' ? company.default_label_template_id : company.default_delivery_template_id;
  const preferred = templates.find(template => template.id === defaultId) || (templates.length === 1 ? templates[0] : null);
  if (!templates.length) versionSelect.options[0].textContent = kind === 'label' ? '该公司尚未上传标签模板，请前往公司与模板上传。' : '该公司尚未上传送货单模板，请前往公司与模板上传。';
  if (preferred) versionSelect.value = preferred.current_version_id;
  return true;
}

const recycleSelection=new Set();
function initializeSettingsWorkspace(){const page=create('section','hidden');page.id='settings-page';page.innerHTML=`<div class="page-heading"><div><h1>设置</h1><p>管理保存位置、常用公司和生成默认值。</p></div></div><div class="settings-grid"><section class="settings-card"><h2>常规设置</h2><div class="settings-form"><label>默认保存目录<div><input id="setting-directory" readonly><button id="choose-directory" class="mini">选择</button></div></label><label>默认公司<select id="setting-company"><option value="">未设置</option></select></label><label>日期格式<select id="setting-date-format"><option value="YYYY-MM-DD">年-月-日</option><option value="YYYY/MM/DD">年/月/日</option></select></label><label>数字格式<select id="setting-number-format"><option value="standard">标准</option><option value="grouped">千位分隔</option></select></label></div><div class="settings-actions"><button id="save-general-settings" class="primary-button">保存常规设置</button></div></section><section class="settings-card"><h2>生成设置</h2><div class="settings-form"><label>默认二维码尺寸<input id="setting-qr-size" required type="number" min="120" max="260"></label><label>送货单位<input id="setting-sender-name"></label><label>送货经手人<input id="setting-sender-contact"></label></div><div class="settings-actions"><button id="save-generation-settings" class="primary-button">保存生成设置</button></div></section><section class="settings-card wide"><h2>关于软件</h2><div id="about-info"></div><p class="muted">数据库迁移使用兼容的版本化 SQLite 备份；模板、历史快照、映射规则和设置全部随数据库迁移。</p></section></div>`;document.querySelector('.content').append(page);Object.assign(el,Object.fromEntries([...page.querySelectorAll('[id]')].map(x=>[x.id,x])));const databasePage=create("section","hidden");databasePage.id="database-page";databasePage.innerHTML="<div class=\"page-heading\"><div><h1>数据库管理</h1><p>查看本地数据库、创建备份和恢复误删的送货明细。</p></div></div><div class=\"settings-grid\"><section class=\"settings-card wide\"><h2>数据库状态</h2><div id=\"database-stats\" class=\"stats-grid\"></div><p id=\"database-path\" class=\"database-path\"></p><div class=\"settings-actions\"><button id=\"backup-database\" class=\"primary-button\">备份数据库</button><button id=\"restore-database\" class=\"danger-button\">恢复数据库</button><button id=\"check-integrity\" class=\"ghost-button\">完整性检查</button></div><p class=\"muted\">迁移到另一台电脑时，请先备份数据库，再在新电脑上恢复备份。备份包含公司、模板、历史记录和设置。</p></section><section class=\"settings-card wide\"><h2>回收站</h2><div class=\"toolbar\"><input id=\"recycle-search\" aria-label=\"搜索回收站\" placeholder=\"搜索已删除明细\"><button id=\"restore-selected\" class=\"primary-button\" disabled>恢复选中</button><button id=\"empty-recycle\" class=\"danger-button\" disabled>清空回收站</button></div><p id=\"recycle-status\" role=\"status\"></p><p id=\"recycle-backup\"></p><div id=\"recycle-list\" class=\"recycle-list\"></div><h3>已删除公司</h3><div id=\"recycle-companies\"></div></section></div>";document.querySelector(".content").append(databasePage);el["database-page"]=databasePage;Object.assign(el,Object.fromEntries([...databasePage.querySelectorAll("[id]")].map(x=>[x.id,x])));el['backup-database'].onclick=backupDatabase;el['restore-database'].onclick=restoreDatabase;el['check-integrity'].onclick=checkIntegrity;el['recycle-search'].oninput=()=>loadRecycle(el['recycle-search'].value);el['restore-selected'].onclick=restoreSelected;el['empty-recycle'].onclick=emptyRecycle;el['choose-directory'].onclick=chooseDirectory;el['save-general-settings'].onclick=saveGeneralSettings;el['save-generation-settings'].onclick=saveGenerationSettings}
async function loadSettingsPage(){try{const [settings,about,companies]=await Promise.all([window.desktopApp.settings.list(),window.desktopApp.app.about(),window.desktopApp.companies.list({})]);applicationSettings=settings;el['setting-directory'].value=settings.defaultSaveDirectory||'';el['setting-company'].innerHTML='<option value="">未设置</option>'+companies.filter(x=>x.is_active).map(x=>`<option value="${x.id}">${esc(x.name)}</option>`).join('');el['setting-company'].value=settings.defaultCompanyId||'';el['setting-date-format'].value=settings.dateFormat||'YYYY-MM-DD';el['setting-number-format'].value=settings.numberFormat||'standard';const label=settings.labelDefaults||{};el['setting-qr-size'].value=label.qrSize||180;const note=settings.deliveryNoteDefaults||{};el['setting-sender-name'].value=note.senderName||'';el['setting-sender-contact'].value=note.senderContact||'';el['about-info'].innerHTML=`<p>${esc(about.name)} · v${esc(about.version)} · MIT</p><p>结构版本 ${about.schemaVersion} · Electron ${esc(about.electron)} · Node.js ${esc(about.node)}</p>${about.buildCommit ? `<p>构建提交 ${esc(about.buildCommit)}</p>` : ''}`}catch(e){toast(errorMessage(e))}}
async function loadDatabasePage(){try{const stats=await window.desktopApp.database.stats();const values=[['结构版本',`v${stats.schemaVersion}`],['数据库大小',formatBytes(stats.fileSize)],['送货明细',stats.deliveryItems],['已删除',stats.deletedItems],['导入批次',stats.importBatches],['送货单',stats.deliveryNotes],['标签批次',stats.labelBatches],['公司 / 模板',`${stats.companies} / ${stats.templates}`]];el['database-stats'].innerHTML=values.map(([k,v])=>`<div class="stat-box"><strong>${esc(v)}</strong><span>${k}</span></div>`).join('');el['database-path'].textContent=stats.databasePath;el['database-path'].title=stats.databasePath;if(stats.lastBackup)el['database-path'].textContent+=` · 最近备份 ${displayDate(stats.lastBackup.created_at)} · SHA-256 ${stats.lastBackup.sha256.slice(0,12)}…`;await loadRecycle(el['recycle-search'].value)}catch(e){toast(errorMessage(e))}}
function formatBytes(value){if(value<1024)return`${value} B`;if(value<1024*1024)return`${(value/1024).toFixed(1)} KB`;return`${(value/1024/1024).toFixed(1)} MB`}
async function backupDatabase(){try{setLoading(true,'正在使用 SQLite 在线备份并校验…');const result=await window.desktopApp.database.exportBackup();if(!result.canceled){toast(`备份完成 · SHA-256 ${result.sha256}`,'success');await loadDatabasePage()}}catch(e){toast(errorMessage(e))}finally{setLoading(false)}}
async function restoreDatabase(){try{setLoading(true,'正在验证并恢复数据库…');const result=await window.desktopApp.database.importBackup();if(!result.canceled){state.selected.clear();recycleSelection.clear();toast(`恢复成功 · 结构版本 ${result.health.schemaVersion}`,'success');await Promise.all([reloadMaster(true),loadDatabasePage(),refreshDatabaseStatus(),loadSettingsPage()])}}catch(e){toast(errorMessage(e))}finally{setLoading(false)}}
async function checkIntegrity(){try{const result=await window.desktopApp.database.integrity();toast(result.ok?`完整性检查通过 · 结构版本 ${result.schemaVersion}`:`完整性检查未通过，请检查数据库备份。`,result.ok?'success':'error')}catch(e){toast(errorMessage(e))}}
async function emptyRecycle() {
  const button = el['empty-recycle'];
  button.disabled = true;
  try {
    const plan = await window.desktopApp.database.recyclePlan();
    if (!plan.removable) return;
    const types = Object.entries(plan.counts).filter(([, count]) => count).map(([type, count]) => type + ' ' + count + ' 条').join('、');
    const confirmation = showMessage('清空回收站？', [], true, '确认清空');
    const details = create('div', 'wide recycle-confirmation');
    for (const text of ['共 ' + plan.total + ' 条，涉及' + types + '。',
      '可永久删除 ' + plan.removable + ' 条，因历史或关联依赖保留 ' + plan.retained + ' 条。',
      '清空前将自动创建本地数据库备份。', '永久删除后无法通过回收站恢复。']) {
      const p = create('p'); p.textContent = text; details.append(p);
    }
    el['message-fields'].append(details);
    if (!await confirmation) return;
    const result = await window.desktopApp.database.emptyRecycle(plan.fingerprint);
    recycleSelection.clear();
    toast('回收站已清理，已创建本地备份。', 'success');
    el['recycle-backup'].textContent = '已永久删除 ' + result.removed + ' 条，保留 ' + result.retained + ' 条。清空前备份保存在 ' + result.backupPath;
    await Promise.all([load(), loadCompanies(), loadPartners(), refreshDatabaseStatus()]);
  } catch (error) { toast(errorMessage(error)); }
  finally { await loadDatabasePage(); }
}

let recycleRequest = 0;
async function loadRecycle(keyword=''){try{
  const token = ++recycleRequest;
  const plan = await window.desktopApp.database.recyclePlan();
  if (token !== recycleRequest) return;
  el['empty-recycle'].disabled = !plan.removable;
  el['recycle-status'].textContent = plan.total ? '共 ' + plan.total + ' 条，可永久删除 ' + plan.removable + ' 条，历史或关联依赖保留 ' + plan.retained + ' 条。' : '回收站为空';
  const matches = row => row.name.includes(keyword.trim());
  const companies = plan.companies.filter(matches);
  let templateTrash = document.getElementById('recycle-templates');
  if (!templateTrash) {
    templateTrash = create('div'); templateTrash.id = 'recycle-templates';
    el['recycle-companies'].after(templateTrash);
  }
  templateTrash.replaceChildren();
  for (const [title, rows, action, restore] of [
    ['已删除常用送货信息', plan.memory, '恢复送货信息', id => window.desktopApp.partners.changeMemory({
      ...plan.memory.find(entry => entry.id === id), action: 'restore'
    })],
    ['已删除模板', plan.templates, '恢复模板', id => window.desktopApp.templateManager.setActive(id, true)],
    ['已删除往来单位', plan.partners, '恢复单位', id => window.desktopApp.database.restorePartner(id)]
  ]) {
    const heading = create('h3'); heading.textContent = title;
    templateTrash.append(heading);
    for (const entry of rows.filter(matches)) {
      const row = create('div', 'history-row');
      row.textContent = (entry.company ? entry.company + ' · ' : '') + entry.name + (entry.keep ? '（关联保留）' : '');
      const button = create('button', 'mini');
      button.textContent = entry.is_active ? '随公司恢复' : action;
      button.disabled = Boolean(entry.is_active);
      button.onclick = async () => {
        try { await restore(entry.id); await loadDatabasePage(); }
        catch (error) { toast(errorMessage(error)); }
      };
      row.append(button);
      templateTrash.append(row);
    }
  }
  el['recycle-companies'].innerHTML = companies.map(company => `<div class="history-row"><span>${esc(company.name)}</span><button class="mini" data-restore-company="${esc(company.id)}">恢复公司</button></div>`).join('');
  el['recycle-companies'].onclick = async event => {
    const id = event.target.dataset.restoreCompany;
    if (!id) return;
    try {
      if (await confirmDialog('恢复该公司及其模板选择？')) {
        await window.desktopApp.companies.restore(id);
        await loadRecycle(keyword);
      }
    } catch (error) { toast(errorMessage(error)); }
  };
const result=await window.desktopApp.items.deleted({keyword,limit:200,offset:0});if(token!==recycleRequest)return;el['recycle-list'].innerHTML=result.rows.map(x=>`<label class="recycle-row"><input type="checkbox" data-recycle="${x.id}" ${recycleSelection.has(x.id)?'checked':''}><span>${esc(x.customer_name)}</span><span>${esc(x.product_name)} · ${esc(x.source_name)}</span><span>${esc(displayDate(x.deleted_at))}</span></label>`).join('')||'<p class="template-config muted">暂无匹配的已删除明细</p>';el['recycle-list'].onchange=e=>{if(!e.target.dataset.recycle)return;e.target.checked?recycleSelection.add(e.target.dataset.recycle):recycleSelection.delete(e.target.dataset.recycle);el['restore-selected'].disabled=!recycleSelection.size};el['restore-selected'].disabled=!recycleSelection.size}catch(e){toast(errorMessage(e))}}
async function restoreSelected(){if(!recycleSelection.size||!await confirmDialog(`确认恢复 ${recycleSelection.size} 条明细？`))return;try{const result=await window.desktopApp.items.restore([...recycleSelection]);recycleSelection.clear();toast(`已恢复 ${result.affected} 条明细`,'success');await loadRecycle();await load();await loadDatabasePage()}catch(e){toast(errorMessage(e))}}
async function chooseDirectory(){try{const result=await window.desktopApp.settings.selectDirectory();if(!result.canceled){el['setting-directory'].value=result.path;el['setting-directory'].dataset.edited='1'}}catch(e){toast(errorMessage(e))}}
async function saveGeneralSettings(){try{for(const [key,value] of [['defaultSaveDirectory',el['setting-directory'].value||null],['defaultCompanyId',el['setting-company'].value||null],['dateFormat',el['setting-date-format'].value],['numberFormat',el['setting-number-format'].value]])await window.desktopApp.settings.set(key,value);applicationSettings=await window.desktopApp.settings.list();["directory","company","date-format","number-format"].forEach(id=>delete el['setting-'+id].dataset.edited);toast('常规设置已保存','success')}catch(e){toast(errorMessage(e))}}
async function saveGenerationSettings(){if(!el['setting-qr-size'].reportValidity())return;try{const labelDefaults={...applicationSettings.labelDefaults,qrSize:Number(el['setting-qr-size'].value)},deliveryNoteDefaults={senderName:el['setting-sender-name'].value.trim(),senderContact:el['setting-sender-contact'].value.trim()};await window.desktopApp.settings.set('labelDefaults',labelDefaults);await window.desktopApp.settings.set('deliveryNoteDefaults',deliveryNoteDefaults);applicationSettings=await window.desktopApp.settings.list();["qr-size","sender-name","sender-contact"].forEach(id=>delete el['setting-'+id].dataset.edited);toast('生成设置已保存','success')}catch(e){toast(errorMessage(e))}}
initializeSettingsWorkspace();el['settings-page']=document.querySelector('#settings-page');window.desktopApp.settings.list().then(x=>{applicationSettings=x}).catch(()=>{});
const phase8NoteGenerate=el['generate-note'].onclick;el['generate-note'].onclick=async()=>{try{if(!Object.keys(applicationSettings).length)applicationSettings=await window.desktopApp.settings.list();const defaults=applicationSettings.deliveryNoteDefaults||{};if(defaults.senderName)el['sender-name'].value=defaults.senderName;if(defaults.senderContact)el['sender-contact'].value=defaults.senderContact;await phase8NoteGenerate()}catch(error){toast(errorMessage(error))}};

const loadPartners = initializePartnerWorkspace();
initializeNavigation();
