'use strict';

function memoryCombo(input, options, choose) {
  const list = create('div', 'memory-options');
  list.id = input.id + '-options';
  list.setAttribute('role', 'listbox');
  input.after(list);
  input.autocomplete = 'off';
  input.setAttribute('role', 'combobox');
  input.setAttribute('aria-autocomplete', 'list');
  input.setAttribute('aria-controls', list.id);
  let active, append;
  function close() {
    active = -1;
    list.onscroll = null;
    list.replaceChildren();
    list.hidden = true;
    input.setAttribute('aria-expanded', 'false');
    input.removeAttribute('aria-activedescendant');
  }
  function show(filter = '') {
    close();
    const query = filter.trim().toLowerCase();
    const matches = Array.from(options()).filter(value => value.toLowerCase().includes(query));
    function addOption(value) {
      const option = create('div');
      option.id = list.id + '-' + list.childElementCount;
      option.setAttribute('role', 'option');
      option.textContent = value;
      option.onmousedown = event => event.preventDefault();
      option.onclick = event => {
        event.preventDefault();
        input.value = value;
        choose(value);
        close();
      };
      list.append(option);
    }
    append = () => {
      const start = list.childElementCount;
      matches.slice(start, start + 60).forEach(addOption);
    };
    append();
    list.onscroll = () => {
      if (list.scrollTop + list.clientHeight >= list.scrollHeight - 40) append();
    };
    list.hidden = !list.childElementCount;
    input.setAttribute('aria-expanded', String(!list.hidden));
  }
  input.onblur = close;
  input.onclick = () => show();
  input.oninput = () => show(input.value);
  input.onkeydown = event => {
    if (event.isComposing) return;
    if (event.key === 'Escape' && !list.hidden) {
      event.preventDefault();
      close();
    } else if (event.key === 'Enter' && active >= 0) {
      event.preventDefault();
      list.children[active].click();
    } else if (['ArrowDown', 'ArrowUp'].includes(event.key)) {
      event.preventDefault();
      if (list.hidden) show();
      if (event.key === 'ArrowDown' && active === list.childElementCount - 1) append();
      const count = list.childElementCount;
      if (!count) return;
      list.children[active]?.removeAttribute('aria-selected');
      active = event.key === 'ArrowDown' ? (active + 1) % count : (active <= 0 ? count : active) - 1;
      const option = list.children[active];
      option.setAttribute('aria-selected', 'true');
      input.setAttribute('aria-activedescendant', option.id);
      option.scrollIntoView({ block: 'nearest' });
    }
  };
  close();
  return { close, refresh: () => { if (input === document.activeElement) show(input.value); } };
}

function setupDeliveryMemory() {
  const address = el['note-address'], contact = el['recipient-contact'];
  const entries = new Map();
  let generation = 0, edited, manual, previous;
  const handlers = () => entries.get(address.value.trim()) || [];
  function selectAddress() {
    const current = address.value.trim();
    if (previous !== current) manual = false;
    previous = current;
    const people = handlers();
    const preferred = people.find(h => h.is_default) || people.find(h => h.last_used);
    if (!manual) contact.value = preferred?.name || (people.length === 1 ? people[0].name : '');
  }
  function editAddress() {
    edited = true;
    contacts.close();
    selectAddress();
  }
  contact.addEventListener('input', () => { manual = true; });
  address.addEventListener('input', editAddress);
  const addresses = memoryCombo(address, () => entries.keys(), editAddress);
  const contacts = memoryCombo(contact, () => handlers().map(h => h.name), () => { manual = true; });
  return async partner => {
    const request = ++generation;
    addresses.close();
    contacts.close();
    entries.clear();
    edited = manual = false;
    previous = address.value = contact.value = '';
    if (!partner) return;
    try {
      const rows = await window.desktopApp.partners.memory(partner.id);
      if (request !== generation) return;
      for (const row of rows) entries.set(row.address, row.handlers);
      if (!edited && !manual) {
        const preferred = rows.find(row => row.is_default) || (rows.length === 1 && rows[0]);
        address.value = preferred?.address || '';
      }
      selectAddress();
      addresses.refresh();
      contacts.refresh();
    } catch (error) { if (request === generation) toast(errorMessage(error)); }
  };
}

function deliveryMemoryPanel(details, partnerId) {
  const panel = create('section', 'memory-panel');
  panel.innerHTML = `<h3>收货信息</h3><div class="toolbar">
    <input type="search" placeholder="搜索地址或经手人" aria-label="搜索地址或经手人">
    <button class="primary-button" data-add-place>新增地址</button></div>
    <div data-places></div>`;
  details.append(panel);
  const results = panel.querySelector('[data-places]');
  const search = panel.querySelector('input');
  let rows = [];
  async function refresh() {
    try {
      rows = await window.desktopApp.partners.memory(partnerId);
      renderRows();
    } catch (error) { toast(errorMessage(error)); }
  }
  details.ontoggle = () => { if (details.open) refresh(); };
  search.oninput = () => renderRows();
  panel.querySelector('button').onclick = () => editor('add');
  function editor(action, place, handler) {
    const dialog = create('dialog');
    const title = action === 'add' ? '新增地址' : action === 'addHandler' ? '新增经手人' : handler ? '编辑经手人' : '编辑地址';
    dialog.innerHTML = `<form><h2>${title}</h2><label>送货地址<textarea name="address" maxlength="1000" required></textarea></label>
      <label>收货经手人<input name="handler" maxlength="100"></label><p role="alert" class="form-error"></p>
      <div class="dialog-actions"><button type="button">取消</button><button class="primary-button">保存</button></div></form>`;
    const form = dialog.querySelector('form');
    const { address, handler: person } = form.elements;
    address.value = place?.address || '';
    address.readOnly = Boolean(handler || action === 'addHandler');
    person.value = handler?.name || '';
    person.parentElement.hidden = action === 'edit' && !handler;
    person.required = !person.parentElement.hidden && action !== 'add';
    form.querySelector('button').onclick = () => dialog.close();
    form.onsubmit = async event => {
      event.preventDefault();
      const save = form.querySelector('.primary-button');
      save.disabled = true;
      try {
        await window.desktopApp.partners.changeMemory({ action, partnerId, addressId: place?.id,
          handlerId: handler?.id, address: address.readOnly ? undefined : address.value, name: person.value });
        dialog.close();
        await refresh();
      } catch (error) { form.querySelector('p').textContent = errorMessage(error); }
      finally { save.disabled = false; }
    };
    dialog.onclose = () => dialog.remove();
    document.body.append(dialog);
    dialog.showModal();
  }
  function renderRows(limit = 60) {
    let shown = 0;
    results.replaceChildren();
    const query = search.value.trim().toLowerCase();
    for (const place of rows) {
      const matches = place.address.toLowerCase().includes(query);
      const handlers = place.handlers.filter(h => matches || h.name.toLowerCase().includes(query));
      if (!matches && !handlers.length) continue;
      if (++shown > limit) {
        const more = create('button', 'mini');
        more.textContent = '显示更多地址';
        more.onclick = () => renderRows(limit + 60);
        results.append(more);
        break;
      }
      function line(item, handler) {
        const row = create('div', handler ? 'memory-line' : 'memory-line place');
        const title = create('strong');
        title.textContent = handler ? '经手人 · ' + handler.name : place.address;
        const stats = create('span', 'muted');
        stats.textContent = (item.last_used ? '最后使用 ' + new Date(item.last_used).toLocaleString('zh-CN') : '尚未使用') + ' · ' + item.uses + ' 次';
        row.append(title, stats);
        const preferred = create('button', 'mini');
        preferred.dataset.preferred = '';
        preferred.setAttribute('aria-pressed', String(Boolean(item.is_default)));
        preferred.textContent = item.is_default ? (handler ? '默认经手人' : '默认地址') : '设为默认';
        preferred.title = item.is_default ? '取消默认' : (handler ? '设为该地址的默认经手人' : '设为默认收货地址');
        preferred.onclick = async () => {
          try {
            await window.desktopApp.partners.changeMemory({ action: item.is_default ? 'clearDefault' : 'setDefault',
              partnerId, addressId: place.id, handlerId: handler?.id });
            await refresh();
          } catch (error) { toast(errorMessage(error)); }
        };
        row.append(preferred);
        function button(text, action) {
          const button = create('button', 'mini');
          button.textContent = text;
          button.onclick = action;
          row.append(button);
        }
        if (!handler) button('新增经手人', () => editor('addHandler', place));
        button('编辑', () => editor('edit', place, handler));
        button(handler ? '删除经手人' : '删除地址', async () => {
          if (!await confirmDialog('将「' + (handler?.name || place.address) + '」移入回收站？历史送货单将保留。', true)) return;
          try {
            await window.desktopApp.partners.changeMemory({ action: 'delete', partnerId, addressId: place.id, handlerId: handler?.id });
            await refresh();
          } catch (error) { toast(errorMessage(error)); }
        });
        results.append(row);
      }
      line(place);
      for (const handler of handlers) line(handler, handler);
    }
    if (!results.childElementCount) results.textContent = query ? '没有匹配的送货信息' : '可提前新增收货地址，也可在成功导出送货单后自动保存。';
  }
}
