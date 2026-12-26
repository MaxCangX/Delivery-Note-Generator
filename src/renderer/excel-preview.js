'use strict';

const workbookDialog = document.createElement('dialog');
workbookDialog.className = 'workbook-dialog';
workbookDialog.innerHTML = `
  <header><h2>Excel 工作簿预览</h2><button data-act="close">返回</button></header>
  <div class="workbook-tools">
    <label>工作表 <select aria-label="工作表"></select></label>
    <button data-act="mode">页面模式</button>
    <button data-act="previous">上一页</button><span class="workbook-page"></span><button data-act="next">下一页</button>
    <button data-act="out">缩小</button><button data-act="in">放大</button>
    <button data-act="reset">恢复 100%</button><button data-act="fit">适应宽度</button><button data-act="fit-window">适应窗口</button>
    <button data-act="screen">全屏</button><button data-act="refresh">刷新</button>
    <button data-act="print">打印当前页</button><button class="primary-button" data-act="export" hidden>导出 Excel</button>
  </div>
  <details class="workbook-qr" hidden><summary>二维码文本</summary><select aria-label="标签序号"></select><pre></pre></details>
  <p class="workbook-status" role="status"></p>
  <div class="workbook-scroll" tabindex="0"><div class="workbook-canvas"></div></div>
`;
document.body.append(workbookDialog);

let workbookSource, workbookPage, workbookToken = 0;
const pendingExports = new WeakSet();
const workbookSheets = workbookDialog.querySelector('.workbook-tools select');
const workbookCanvas = workbookDialog.querySelector('.workbook-canvas');
const workbookScroll = workbookCanvas.parentElement;
const workbookStatus = workbookDialog.querySelector('.workbook-status');
function openExcelPreview(kind, id, onExport = null, onCell = null, qrTexts = []) {
  const qr = workbookDialog.querySelector('.workbook-qr');
  const label = qr.querySelector('select');
  qr.open = false;
  qr.hidden = !qrTexts.some(Boolean);
  label.replaceChildren(...qrTexts.map((_, index) => new Option(String(index + 1), String(index))));
  label.onchange = () => { qr.querySelector('pre').textContent = qrTexts[Number(label.value)] || ''; };
  label.onchange();
  workbookDialog.querySelector('h2').textContent = ({ template: '原始模板预览', 'template-import': '原始模板预览',
    note: '送货单工作簿预览', label: '标签工作簿预览' })[kind] || 'Excel 工作簿预览';
  workbookSource = { kind, id, sheet: 0, page: 0, mode: 'sheet' };
  workbookDialog.exportWorkbook = onExport;
  workbookDialog.pickCell = onCell;
  workbookDialog.querySelector('[data-act="export"]').hidden = !onExport;
  workbookCanvas.style.zoom = '1';
  workbookDialog.querySelector('[data-act="mode"]').textContent = '页面模式';
  if (!workbookDialog.open) workbookDialog.showModal();
  return refreshExcelPreview();
}
function pixels(value, fallback = 0) {
  return (Number.isFinite(value) ? Math.max(0, Math.min(20000, value)) : fallback) + 'px';
}
function workbookCell(cell, mapped) {
  const td = document.createElement('td'), style = cell.style;
  if (workbookDialog.pickCell) {
    td.tabIndex = 0;
    td.setAttribute('aria-label', cell.address);
    const pick = () => {
      workbookDialog.pickCell(cell.address, workbookPage.sheets[workbookSource.sheet], cell.span);
      workbookDialog.close();
    };
    td.onclick = pick;
    td.onkeydown = event => { if (event.key === 'Enter') pick(); };
  }
  td.textContent = cell.text;
  if (mapped) td.className = 'workbook-mapped-cell';
  td.title = cell.address + (style.numberFormat ? ' · ' + style.numberFormat : '') + (cell.text ? '\n' + cell.text : '');
  if (cell.span) [td.rowSpan, td.colSpan] = cell.span;
  td.style.fontFamily = style.font || '';
  if (style.size) td.style.fontSize = pixels(style.size * 4 / 3);
  td.style.fontWeight = style.bold ? 'bold' : 'normal';
  td.style.fontStyle = style.italic ? 'italic' : 'normal';
  td.style.color = style.color || '';
  td.style.backgroundColor = style.fill || '';
  td.style.textAlign = style.horizontal || '';
  td.style.verticalAlign = style.vertical === 'middle' ? 'middle' : style.vertical || '';
  td.style.whiteSpace = style.wrap ? 'pre-wrap' : 'pre';
  for (const [side, edge] of Object.entries(style.border)) {
    if (!edge) continue;
    const kind = /dash/i.test(edge.style) ? 'dashed' : edge.style === 'dotted' || edge.style === 'double' ? edge.style : 'solid';
    td.style.setProperty('border-' + side, `${edge.style === 'double' ? 3 : /medium|thick/i.test(edge.style) ? 2 : 1}px ${kind} ${edge.color || '#333'}`);
  }
  return td;
}
function drawWorkbook(page) {
  const table = document.createElement('table'), cols = table.createTHead().insertRow();
  const headings = workbookSource.mode === 'sheet';
  if (headings) cols.insertCell().textContent = '行';
  for (const col of page.columns) {
    const header = cols.insertCell();
    header.style.width = pixels(col.width);
    header.textContent = headings ? col.label : '';
  }
  if (!headings) cols.className = 'workbook-print-columns';
  const body = table.createTBody();
  for (const row of page.rows) {
    const tr = body.insertRow();
    tr.style.height = pixels(row.height);
    if (headings) tr.insertCell().textContent = row.number;
    row.cells.forEach(cell => tr.append(workbookCell(cell, page.mapped?.includes(cell.address))));
  }
  workbookCanvas.replaceChildren(table);
  const canvasRect = workbookCanvas.getBoundingClientRect();
  const zoom = Number(workbookCanvas.style.zoom) || 1;
  const measuredOffset = (elements, index, position, dimension) => {
    const cell = elements[Math.floor(index)];
    if (cell) {
      const rect = cell.getBoundingClientRect();
      return (rect[position] - canvasRect[position] + rect[dimension] * (index % 1)) / zoom;
    }
    const last = elements.at(-1)?.getBoundingClientRect();
    return last ? (last[position] + last[dimension] - canvasRect[position]) / zoom : 0;
  };
  const columnRects = [...cols.cells].slice(headings ? 1 : 0);
  const rowRects = [...body.rows];
  const xAt = col => measuredOffset(columnRects, col, 'left', 'width');
  const yAt = row => measuredOffset(rowRects, row, 'top', 'height');
  for (const image of page.images) {
    if (!/^data:image\/(png|jpeg|gif);base64,/.test(image.url)) continue;
    const img = document.createElement('img');
    img.alt = '工作簿内嵌图片';
    img.src = image.url;
    const x = xAt(image.col), y = yAt(image.row);
    img.style.left = pixels(x);
    img.style.top = pixels(y);
    img.style.width = pixels(image.width ?? xAt(image.right) - x, 100);
    img.style.height = pixels(image.height ?? yAt(image.bottom) - y, 100);
    workbookCanvas.append(img);
  }
}
async function refreshExcelPreview() {
  const token = ++workbookToken;
  const exportButton = workbookDialog.querySelector('[data-act="export"]');
  exportButton.disabled = true;
  workbookStatus.textContent = '正在读取工作簿…';
  workbookCanvas.replaceChildren();
  try {
    const page = await window.desktopApp.excel.preview(workbookSource);
    if (token !== workbookToken) return;
    workbookPage = page;
    workbookSource.page = page.page;
    workbookSheets.replaceChildren(...page.sheets.map((name, index) => new Option(name, index)));
    workbookSheets.value = workbookSource.sheet;
    workbookDialog.querySelector('.workbook-page').textContent = `第 ${page.page + 1} / ${page.pageCount} 页`;
    workbookDialog.querySelector('[data-act="previous"]').disabled = page.page === 0;
    workbookDialog.querySelector('[data-act="next"]').disabled = page.page + 1 === page.pageCount;
    workbookStatus.textContent = [
      workbookSource.mode === 'page' ? `${page.landscape ? '横向' : '纵向'} · ${page.printArea || '工作表范围'}` : '',
      page.truncated ? '此视图最多显示 100 列。' : '',
      workbookSource.kind.endsWith('-rebuilt') ? '依据历史快照重新生成的预览。' : '',
      page.mapped?.length ? '蓝色轮廓标出已映射的字段。' : '',
      '主题色、复杂数字格式及 Excel 自动分页可能有差异。'
    ].filter(Boolean).join(' ');
    drawWorkbook(page);
    exportButton.disabled = pendingExports.has(workbookSource);
  } catch (error) {
    if (token !== workbookToken) return;
    workbookStatus.textContent = error.message;
    if (workbookSource.kind.endsWith('-history')) {
      const button = document.createElement('button');
      button.textContent = '用历史快照重新生成预览';
      button.onclick = () => openExcelPreview(workbookSource.kind.replace('-history', '-rebuilt'), workbookSource.id);
      workbookStatus.append(' ', button);
    }
  }
}
workbookSheets.onchange = () => {
  workbookSource.sheet = Number(workbookSheets.value);
  workbookSource.page = 0;
  void refreshExcelPreview();
};
workbookDialog.onclick = event => {
  const action = event.target.dataset.act;
  if (!action) return;
  if (action === 'close') return workbookDialog.close();
  if (action === 'export') {
    if (pendingExports.has(workbookSource) || !workbookDialog.exportWorkbook) return;
    const source = workbookSource;
    const button = workbookDialog.querySelector('[data-act="export"]');
    pendingExports.add(source);
    button.disabled = true;
    void Promise.resolve().then(() => workbookDialog.exportWorkbook()).finally(() => {
      pendingExports.delete(source);
      if (workbookSource === source) button.disabled = false;
    });
    return;
  }
  if (action === 'screen') return workbookDialog.classList.toggle('workbook-full');
  if (action === 'print') return window.print();
  const zoom = Number(workbookCanvas.style.zoom) || 1;
  if (action === 'in') return void (workbookCanvas.style.zoom = String(Math.min(3, zoom + 0.15)));
  if (action === 'out') return void (workbookCanvas.style.zoom = String(Math.max(0.35, zoom - 0.15)));
  if (action === 'reset') return void (workbookCanvas.style.zoom = '1');
  if (action === 'fit' || action === 'fit-window') {
    if (workbookCanvas.offsetWidth) workbookCanvas.style.zoom = String(Math.min(2, workbookScroll.clientWidth / workbookCanvas.offsetWidth, action === 'fit-window' ? workbookScroll.clientHeight / workbookCanvas.offsetHeight : 2));
    return;
  }
  if (action === 'mode') {
    workbookSource.mode = workbookSource.mode === 'page' ? 'sheet' : 'page';
    event.target.textContent = workbookSource.mode === 'page' ? '工作表模式' : '页面模式';
    workbookSource.page = 0;
  }
  if (action === 'next' && workbookPage) workbookSource.page++;
  if (action === 'previous' && workbookPage) workbookSource.page--;
  void refreshExcelPreview();
};
