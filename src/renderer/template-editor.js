'use strict';

function createTemplateEditor(initial, kind, analysis, source) {
  const mapping = structuredClone(initial);
  const columnNumber = letters => [...letters].reduce((number, letter) => number * 26 + letter.charCodeAt(0) - 64, 0);
  const columnLetters = number => {
    let letters = '';
    while (number > 0) {
      const index = (number - 1) % 26;
      letters = String.fromCharCode(65 + index) + letters;
      number = Math.floor((number - 1) / 26);
    }
    return letters;
  };
  const editor = document.createElement('section');
  editor.className = 'template-editor';
  const choices = new Map(importedColumns.map(([id, key]) => [id, dynamicDisplayName(key)]));
  const targetName = key => key === 'senderName' ? '送货单位' : zhCN.field(key) || '模板字段';
  const missing = '数据来源已不存在，请重新选择';
  function markMissing(control) {
    control.dataset.missing = '';
    control.setAttribute('aria-invalid', 'true');
    const warning = create('span', 'notice');
    warning.textContent = missing;
    control.after(warning);
    control.addEventListener('change', () => {
      delete control.dataset.missing;
      control.removeAttribute('aria-invalid');
      warning.remove();
    }, { once: true });
  }
  const fieldSelect = (value, allowBlank = false, independent = false) => {
    const input = document.createElement('select');
    input.setAttribute('aria-label', '来源字段');
    input.add(new Option(allowBlank ? '沿用模板规则' : '请选择总表字段', ''));
    const group = (title, entries) => {
      const node = create('optgroup');
      node.label = title;
      for (const [key, label] of entries) node.append(new Option(label, key));
      input.append(node);
    };
    group('当前总表', choices);
    if (independent) {
      group('往来单位', ['companyName','address','recipientName','recipientContact','senderName','senderContact'].map(k => [k, targetName(k)]));
      group('系统信息', ['noteNumber','date'].map(k => [k, targetName(k)]));
    }
    if (value) {
      input.value = value;
      if (input.selectedIndex < 0) {
        input.options[0].text = missing;
        input.options[0].disabled = true;
        input.selectedIndex = 0;
        input.setAttribute('aria-invalid', 'true');
        input.addEventListener('change', () => input.removeAttribute('aria-invalid'), { once: true });
      }
    }
    return input;
  };
  const section = title => {
    const part = document.createElement('fieldset');
    const legend = document.createElement('legend');
    legend.textContent = title;
    part.append(legend);
    editor.append(part);
    return part;
  };
  const controls = [];
  const input = (part, label, value, save, type = 'text', pick = false) => {
    const wrapper = document.createElement('label');
    wrapper.textContent = label;
    const control = document.createElement('input');
    control.type = type;
    control.value = value ?? '';
    wrapper.append(control);
    part.append(wrapper);
    if (pick) {
      const button = document.createElement('button');
      button.type = 'button';
      button.textContent = '从工作簿选取';
      button.onclick = () => openExcelPreview(source.kind, source.id, null, (cell, sheet, span) => {
        sheetSelect.value = sheet;
        const [, letters, row] = /^([A-Z]+)(\d+)$/.exec(cell);
        if (type === 'number') control.value = Number(row);
        else if (span && label.includes('右下角')) control.value = columnLetters(columnNumber(letters) + span[1] - 1) + (Number(row) + span[0] - 1);
        else control.value = cell;
      });
      part.append(button);
    }
    controls.push(() => save(control.value.trim()));
  };
  const worksheet = section('工作表与原始模板');
  const sheetSelect = document.createElement('select');
  sheetSelect.setAttribute('aria-label', '映射工作表');
  for (const name of new Set([mapping.sheetName, ...(analysis?.sheets || [])])) sheetSelect.add(new Option(name, name));
  sheetSelect.value = mapping.sheetName;
  sheetSelect.disabled = Boolean(mapping.profile);
  worksheet.append(sheetSelect);
  const preview = document.createElement('button');
  preview.type = 'button';
  preview.textContent = '打开原始模板';
  preview.onclick = () => openExcelPreview(source.kind, source.id);
  worksheet.append(preview);
  controls.push(() => { mapping.sheetName = sheetSelect.value; });

  function editableRows(title, original, save, numeric = false) {
    const part = section(title);
    const rows = document.createElement('div');
    const add = (key, target) => {
      const row = document.createElement('div');
      const field = fieldSelect(key, false, title !== '明细字段');
      row.append(field);
      const destination = document.createElement('input');
      destination.type = numeric ? 'number' : 'text';
      destination.setAttribute('aria-label', numeric ? '目标列号' : '目标单元格');
      destination.value = target ?? '';
      row.append(destination);
      const pick = document.createElement('button');
      pick.type = 'button';
      pick.textContent = '选取';
      pick.onclick = () => openExcelPreview(source.kind, source.id, null, (cell, sheet) => {
        sheetSelect.value = sheet;
        destination.value = numeric ? columnNumber(cell.match(/^[A-Z]+/)[0]) : cell;
      });
      row.append(pick);
      const remove = document.createElement('button');
      remove.type = 'button';
      remove.textContent = '删除';
      remove.onclick = () => row.remove();
      row.append(remove);
      rows.append(row);
    };
    for (const [key, target] of Object.entries(original || {})) if (target != null && target !== '') add(key, target);
    const append = document.createElement('button');
    append.type = 'button';
    append.textContent = '添加字段';
    append.onclick = () => add(undefined, '');
    part.append(rows, append);
    controls.push(() => {
      const entries = [...rows.children].map(row => [row.children[0].value, row.children[1].value.trim()]);
      const mapped = entries.filter(([, target]) => target);
      if (mapped.some(([key]) => !key)) throw new Error(missing);
      if (new Set(mapped.map(([key]) => key)).size !== mapped.length) throw new Error('同一字段只能配置一次。');
      save(Object.fromEntries(mapped.map(([key, target]) => [key, numeric ? Number(target) : target.toUpperCase()])));
    });
  }

  if (mapping.profile) {
    const part = section('客户模板字段来源');
    const targets = analysis?.profileFields || Object.keys(mapping.sources || {});
    const entries = targets.map(key => {
      const label = document.createElement('label');
      label.textContent = targetName(key);
      const field = fieldSelect(mapping.sources?.[key] || '', true);
      const transform = document.createElement('select');
      transform.setAttribute('aria-label', (targetName(key)) + '格式');
      transform.append(new Option('保留原格式', ''), new Option('日期转为 YYYYMMDD', 'YYYYMMDD'));
      transform.value = mapping.transforms?.[key] || '';
      label.append(field, transform); part.append(label);
      return [key, field, transform];
    });
    controls.push(() => {
      mapping.sources = Object.fromEntries(entries.map(([key, field]) => [key, field.value]).filter(([, value]) => value));
      mapping.transforms = Object.fromEntries(entries.filter(([, field, transform]) => field.value && transform.value)
        .map(([key, , transform]) => [key, transform.value]));
    });
    const advanced = section('明确指定数据来源');
    const types = [['', '沿用现有关联'], ['master', '总表字段'], ['sender', '送货单位'],
      ['recipient', '收货单位'], ['system', '系统信息'], ['sum', '按列求和'],
      ['constant', '固定值'], ['manual', '手动补充'], ['original', '保留模板原值']];
    const units = [['name', '全称'], ['address', '地址'], ['contact', '联系人'], ['phone', '电话']];
    const system = [['deliveryDate', '送货日期'], ['noteNumber', '单据编号'], ['generatedDate', '生成日期']];
    const bindings = targets.map((key, index) => {
      const [, simple] = entries[index];
      const saved = mapping.bindings?.[key];
      const row = create('details');
      const summary = create('summary');
      summary.textContent = targetName(key);
      row.dataset.target = key;
      row.append(summary);
      advanced.append(row);
      const attach = (title, control) => {
        const label = create('label');
        label.textContent = title;
        label.append(control);
        row.append(label);
        return control;
      };
      const type = attach('数据来源', create('select'));
      for (const [id, title] of types) type.add(new Option(title, id));
      type.value = saved?.type || '';
      const field = attach('来源字段', create('select'));
      const fixed = attach('固定值', create('input'));
      fixed.maxLength = 1000;
      fixed.value = saved?.type === 'constant' ? saved.field : '';
      const format = attach('输出格式', create('select'));
      format.add(new Option('原值', ''));
      format.add(new Option('日期转 YYYYMMDD', 'YYYYMMDD'));
      format.value = saved?.format || '';
      const prefix = attach('前缀', create('input'));
      const suffix = attach('后缀', create('input'));
      prefix.maxLength = suffix.maxLength = 100;
      prefix.value = saved?.prefix || '';
      suffix.value = saved?.suffix || '';
      const precision = attach('保留小数位', create('input'));
      precision.type = 'number'; precision.min = '0'; precision.max = '10';
      precision.value = saved?.precision ?? '';
      const search = attach('查找来源字段', create('input'));
      search.type = 'search';
      search.oninput = () => {
        for (const option of field.options) option.hidden = Boolean(option.value && !option.text.toLowerCase().includes(search.value.toLowerCase()));
      };
      const required = attach('必填', create('input'));
      required.type = 'checkbox';
      required.checked = Boolean(saved?.required);
      const refresh = value => {
        const source = type.value;
        simple.parentElement.hidden = Boolean(source);
        if (source) simple.removeAttribute('aria-invalid');
        else if (simple.selectedOptions[0]?.disabled) simple.setAttribute('aria-invalid', 'true');
        const fields = ['master', 'sum'].includes(source) ? importedColumns.map(([id, key]) => [id, dynamicDisplayName(key)])
          : source === 'system' ? system : ['sender', 'recipient'].includes(source) ? units : [];
        field.replaceChildren(new Option('请选择', ''), ...fields.map(([id, title]) => new Option(title, id)));
        if (value && ['master', 'sum'].includes(source) && !fields.some(([id]) => id === value)) {
          field.options[0].text = missing;
          summary.textContent = targetName(key) + ' · 数据来源已不存在';
          markMissing(field);
          row.open = true;
        }
        field.value = fields.some(([id]) => id === value) ? value : '';
        search.value = '';
        search.parentElement.hidden = !['master','sum'].includes(source);
        field.onchange = () => { summary.textContent = targetName(key); };
        field.parentElement.hidden = !fields.length && !['master', 'sum'].includes(source);
        fixed.parentElement.hidden = source !== 'constant';
      };
      type.onchange = () => {
        field.dispatchEvent(new Event('change'));
        refresh('');
      };
      refresh(saved?.field);
      return () => [key, type.value && { ...saved, type: type.value,
        field: type.value === 'constant' ? fixed.value : field.value,
        prefix: prefix.value || undefined, suffix: suffix.value || undefined,
        precision: precision.value === '' ? undefined : Number(precision.value),
        format: format.value || undefined, required: required.checked }];
    });
    controls.push(() => { mapping.bindings = Object.fromEntries(bindings.map(read => read()).filter(([, value]) => value)); });
    if (mapping.profile === 'layoutC-delivery') {
      const copies = document.createElement('select');
      copies.setAttribute('aria-label', '联单份数');
      copies.add(new Option('保留两联', 'two'));
      copies.add(new Option('只生成首联', 'one'));
      copies.value = mapping.singleCopy ? 'one' : 'two';
      part.append(copies);
      controls.push(() => { mapping.singleCopy = copies.value === 'one'; });
    }
  } else if (kind === 'delivery_note') {
    const detail = mapping.detail ||= {};
    const rows = section('送货单明细区域');
    input(rows, '表头行', detail.headerRow, value => { detail.headerRow = Number(value) || null; }, 'number', true);
    input(rows, '明细起始行', detail.startRow, value => { detail.startRow = Number(value) || null; }, 'number', true);
    input(rows, '明细最后一行', detail.footerStartRow ? detail.footerStartRow - 1 : '', value => {
      detail.footerStartRow = value ? Number(value) + 1 : null;
    }, 'number', true);
    input(rows, '第二联明细起始行（可选）', detail.repeatStartRow, value => {
      if (value) detail.repeatStartRow = Number(value);
      else delete detail.repeatStartRow;
    }, 'number', true);
    editableRows('固定字段', mapping.cells, value => { mapping.cells = value; });
    editableRows('明细字段', detail.columns, value => { detail.columns = value; }, true);
    const totals = section('合计区域');
    for (const key of ['sheets','quantity','netWeight','grossWeight','pcs']) {
      const label = create('label');
      label.textContent = targetName(key) + '合计来源';
      const select = fieldSelect(mapping.totalSources?.[key], true);
      label.append(select);
      totals.append(label);
      controls.push(() => {
        if (select.value) (mapping.totalSources ||= {})[key] = select.value;
        else if (mapping.totalSources) delete mapping.totalSources[key];
      });
    }
    input(totals, '张数合计单元格', mapping.totals?.sheetsCell, value => { (mapping.totals ||= {}).sheetsCell = value.toUpperCase() || null; }, 'text', true);
    input(totals, '数量合计单元格', mapping.totals?.quantityCell, value => { (mapping.totals ||= {}).quantityCell = value.toUpperCase() || null; }, 'text', true);
    for (const [field, title] of [['netWeight', '净重'], ['grossWeight', '毛重'], ['pcs', 'PCS']]) {
      const key = field + 'Cell';
      input(totals, title + '合计单元格', mapping.totals?.[key], value => {
        if (value) (mapping.totals ||= {})[key] = value.toUpperCase();
        else if (mapping.totals) delete mapping.totals[key];
      }, 'text', true);
    }
  } else {
    const label = mapping.label ||= {};
    const block = section('标签区块');
    input(block, '起始行', label.startRow, value => { label.startRow = Number(value) || null; }, 'number', true);
    input(block, '结束行', label.endRow, value => { label.endRow = Number(value) || null; }, 'number', true);
    editableRows('标签字段', label.cells, value => { label.cells = value; });
  }

  if (!mapping.profile) {
    const print = section('打印区域');
    const [first, last] = (mapping.printArea || '').split(':');
    const corners = [first, last];
    input(print, '打印左上角', first, value => { corners[0] = value.toUpperCase(); }, 'text', true);
    input(print, '打印右下角', last, value => { corners[1] = value.toUpperCase(); }, 'text', true);
    controls.push(() => {
      if (corners.some(Boolean)) mapping.printArea = corners.join(':');
      else delete mapping.printArea;
    });
  }

  if (kind === 'label' && mapping.profile !== 'layoutC-label') {
    const qr = section('二维码区域与字段');
    const range = { ...mapping.qrRange };
    const enabled = document.createElement('select');
    enabled.setAttribute('aria-label', '二维码状态');
    enabled.append(new Option('不使用二维码', 'off'), new Option('使用二维码', 'on'));
    enabled.value = (mapping.qrEnabled ?? Boolean(mapping.qrRange)) ? 'on' : 'off';
    qr.append(enabled);
    input(qr, '左上角', range.startCell, value => { range.startCell = value.toUpperCase(); }, 'text', true);
    input(qr, '右下角', range.endCell, value => { range.endCell = value.toUpperCase(); }, 'text', true);
    const fields = fieldSelect(undefined, false, true);
    fields.options[0].remove();
    fields.multiple = true;
    fields.setAttribute('aria-label', '二维码字段');
    for (const option of fields.options) option.selected = (mapping.qrFields || []).includes(option.value);
    qr.append(fields);
    if ((mapping.qrFields || []).some(key => ![...fields.options].some(option => option.value === key))) {
      markMissing(fields);
      enabled.addEventListener('change', () => {
        if (enabled.value === 'off') fields.dispatchEvent(new Event('change'));
      });
    }
    if (analysis?.qrCandidate) {
      const candidate = document.createElement('button');
      candidate.type = 'button';
      candidate.dataset.qrCandidate = '';
      candidate.textContent = `试用空白区 ${analysis.qrCandidate.startCell}:${analysis.qrCandidate.endCell}`;
      candidate.onclick = () => {
        const [first, last] = qr.querySelectorAll('input');
        enabled.value = 'on';
        first.value = analysis.qrCandidate.startCell;
        last.value = analysis.qrCandidate.endCell;
      };
      qr.append(candidate);
    }
    controls.push(() => {
      mapping.qrEnabled = enabled.value === 'on';
      if (mapping.qrEnabled) mapping.qrRange = range;
      else if (mapping.qrRange != null) mapping.qrRange = null;
      const selected = [...fields.selectedOptions].map(option => option.value);
      if (selected.length) mapping.qrFields = selected;
      else delete mapping.qrFields;
    });
  }
  const alert = create('button', 'missing-source');
  alert.type = 'button';
  alert.onclick = () => {
    const control = editor.querySelector('[aria-invalid=true]');
    if (!control) return;
    const detail = control.closest('details');
    if (detail) detail.open = true;
    control.scrollIntoView({ block: 'center' });
    control.focus();
  };
  const updateAlert = () => {
    const count = editor.querySelectorAll('[aria-invalid=true]').length;
    alert.hidden = !count;
    alert.textContent = count + ' 项数据来源已不存在，点击重新选择';
  };
  editor.prepend(alert);
  editor.addEventListener('change', updateAlert);
  editor.addEventListener('click', updateAlert);
  updateAlert();
  editor.readMapping = () => {
    if (editor.querySelector('[aria-invalid=true]')) throw new Error(missing);
    controls.forEach(read => read());
    for (const key of Object.keys(mapping.bindings || {})) {
      delete mapping.sources[key];
      delete mapping.transforms[key];
    }
    return structuredClone(mapping);
  };
  return editor;
}
