'use strict';

function initializePartnerWorkspace() {
  const page = create('section', 'hidden');
  page.id = 'partners-page';
  page.innerHTML = `<div class="page-heading"><h1>往来单位管理</h1></div>
    <section class="settings-card">
      <div class="toolbar"><select data-role aria-label="单位角色">
        <option value="">全部单位</option><option value="sender">送货单位</option><option value="recipient">收货单位</option>
      </select><input data-search type="search" placeholder="搜索单位" aria-label="搜索单位">
      <button class="primary-button" data-new>创建单位</button></div>
      <div data-results></div>
    </section>`;
  document.querySelector('.content').append(page);
  el[page.id] = page;
  const results = page.querySelector('[data-results]');
  let request = 0;
  async function refresh() {
    const current = ++request;
    try {
      const rows = await window.desktopApp.partners.list({
        role: page.querySelector('[data-role]').value,
        keyword: page.querySelector('[data-search]').value
      });
      if (current !== request) return;
      results.replaceChildren();
      if (!rows.length) results.textContent = '暂无符合条件的单位';
      for (const row of rows) {
        const details = create('details', 'settings-card');
        const summary = create('summary');
        summary.textContent = [row.name, row.origin_company_id && !row.linked_active && '原公司已删除', row.is_sender && '送货', row.is_recipient && '收货',
          row.is_default_sender && '默认送货单位'].filter(Boolean).join(' · ');
        details.append(summary);
        const info = create('p');
        info.textContent = [row.short_name, row.notes,
          ...row.addresses.map(item => item.address + (item.is_default ? '（默认地址）' : '')),
          ...row.contacts.map(item => [item.name, item.phone, item.is_default && '默认联系人'].filter(Boolean).join(' '))]
          .filter(Boolean).join(' · ');
        details.append(info);
        const edit = create('button', 'mini');
        edit.textContent = '编辑';
        edit.onclick = () => openPartnerEditor(row, refresh);
        const remove = create('button', 'mini danger');
        remove.textContent = '删除';
        remove.onclick = async () => {
          if (!await confirmDialog(`删除往来单位「${row.name}」？历史文件和记录将保留。`, true)) return;
          try {
            await window.desktopApp.partners.delete(row.id);
            await refresh();
          } catch (error) { toast(errorMessage(error)); }
        };
        details.append(edit, remove);
        if (row.is_recipient) deliveryMemoryPanel(details, row.id);
        results.append(details);
      }
    } catch (error) { toast(errorMessage(error)); }
  }
  page.querySelector('[data-role]').onchange = refresh;
  page.querySelector('[data-search]').oninput = refresh;
  page.querySelector('[data-new]').onclick = () => openPartnerEditor(null, refresh);
  return refresh;
}

function openPartnerEditor(partner, refresh) {
  const dialog = create('dialog');
  dialog.innerHTML = `<form><h2>${partner ? '编辑单位' : '创建单位'}</h2>
    <div class="form-grid">
      <label>单位全称<input name="name" maxlength="255" required></label>
      <label>单位简称<input name="shortName" maxlength="255"></label>
      <label>送货单位<input name="sender" type="checkbox"></label>
      <label>收货单位<input name="recipient" type="checkbox"></label>
      <label>设为默认送货单位<input name="defaultSender" type="checkbox"></label>
      <label>备注<textarea name="notes" maxlength="1000"></textarea></label>
    </div>
    <h3>联系人</h3><div data-contacts></div><button type="button" data-add-contact>添加联系人</button>
    <h3>单位地址</h3><p class="muted">送货单使用的收货地址与经手人请在单位下方的「收货信息」中维护。</p><div data-addresses></div><button type="button" data-add-address>添加地址</button>
    <p data-error role="alert"></p>
    <div class="dialog-actions"><button type="button" data-cancel>取消</button>
      <button type="submit" class="primary-button">保存</button></div></form>`;
  const form = dialog.querySelector('form');
  const contacts = form.querySelector('[data-contacts]');
  const addresses = form.querySelector('[data-addresses]');
  for (const [name, value] of Object.entries({
    name: partner?.name, shortName: partner?.short_name, notes: partner?.notes,
    sender: partner?.is_sender, recipient: partner?.is_recipient, defaultSender: partner?.is_default_sender
  })) {
    const input = form.elements.namedItem(name);
    if (input.type === 'checkbox') input.checked = Boolean(value);
    else input.value = value || '';
  }
  function updateContactOptions() {
    for (const select of addresses.querySelectorAll('select')) {
      const current = select.value;
      select.replaceChildren(new Option('未关联', ''));
      for (const contact of contacts.children) {
        const label = contact.querySelector('[data-name]').value || contact.querySelector('[data-phone]').value || '未命名联系人';
        select.add(new Option(label, contact.dataset.id));
      }
      select.value = [...select.options].some(option => option.value === current) ? current : '';
    }
  }
  function addRow(container, entry = {}) {
    const isContact = container === contacts;
    const row = create('div', 'form-grid');
    row.dataset.id = entry.id || String(++serial);
    row.innerHTML = (isContact
      ? '<label>姓名<input data-name maxlength="255"></label><label>电话<input data-phone type="tel" maxlength="100"></label>'
      : '<label>地址<input data-address maxlength="1000" required></label><label>关联联系人<select></select></label>')
      + '<label>默认<input type="checkbox" data-default></label><button type="button">移除</button>';
    container.append(row);
    const defaultInput = row.querySelector('[data-default]');
    defaultInput.checked = Boolean(entry.is_default);
    defaultInput.onchange = () => {
      if (defaultInput.checked) for (const input of container.querySelectorAll('[data-default]')) input.checked = input === defaultInput;
    };
    row.querySelector('button').onclick = () => { row.remove(); updateContactOptions(); };
    if (isContact) {
      row.querySelector('[data-name]').value = entry.name || '';
      row.querySelector('[data-phone]').value = entry.phone || '';
      row.oninput = updateContactOptions;
    } else {
      row.querySelector('[data-address]').value = entry.address || '';
      updateContactOptions();
      row.querySelector('select').value = entry.contact_id || '';
    }
    updateContactOptions();
  }
  let serial = 0;
  for (const contact of partner?.contacts || []) addRow(contacts, contact);
  for (const address of partner?.addresses || []) addRow(addresses, address);
  form.querySelector('[data-add-contact]').onclick = () => addRow(contacts);
  form.querySelector('[data-add-address]').onclick = () => addRow(addresses);
  form.querySelector('[data-cancel]').onclick = () => dialog.close();
  form.onsubmit = async event => {
    event.preventDefault();
    const save = form.querySelector('[type=submit]');
    save.disabled = true;
    const entries = [...contacts.children];
    const values = new FormData(form);
    try {
      await window.desktopApp.partners.save({
        id: partner?.id, name: values.get('name'), shortName: values.get('shortName'), notes: values.get('notes'),
        sender: values.has('sender'), recipient: values.has('recipient'), defaultSender: values.has('defaultSender'),
        contacts: entries.map(row => ({
          name: row.querySelector('[data-name]').value, phone: row.querySelector('[data-phone]').value,
          isDefault: row.querySelector('[data-default]').checked
        })),
        addresses: [...addresses.children].map(row => ({
          address: row.querySelector('[data-address]').value,
          contactIndex: row.querySelector('select').value ? entries.findIndex(contact => contact.dataset.id === row.querySelector('select').value) : null,
          isDefault: row.querySelector('[data-default]').checked
        }))
      });
      dialog.close();
      await refresh();
    } catch (error) { form.querySelector('[data-error]').textContent = errorMessage(error); }
    finally { save.disabled = false; }
  };
  dialog.addEventListener('close', () => dialog.remove(), { once: true });
  document.body.append(dialog);
  dialog.showModal();
}

function createGenerationPartnerSelectors(partners, companySelect, companies, kind) {
  const section = create('div', 'form-grid');
  const senderName = el['sender-name'];
  const senderContact = el['sender-contact'];
  function selector(title) {
    const label = create('label');
    const select = create('select');
    label.textContent = title;
    label.append(select);
    section.append(label);
    return select;
  }
  const senderSelect = selector('送货单位');
  const senderAddressSelect = selector('送货单位地址');
  const senderContactSelect = selector('送货联系人');
  const addressSelect = kind === 'note' ? null : selector('收货地址');
  const recipientContactSelect = kind === 'note' ? null : selector('收货联系人');
  const selectContacts = (select, partner, linkedId) => {
    const contacts = partner?.contacts || [];
    select.replaceChildren(new Option('未选择', ''), ...contacts.map(item =>
      new Option([item.name, item.phone].filter(Boolean).join(' · '), item.id)));
    select.value = linkedId || contacts.find(item => item.is_default)?.id || (contacts.length === 1 ? contacts[0].id : '');
    select.parentElement.hidden = contacts.length === 0;
    return contacts;
  };
  const senders = partners.filter(item => item.is_sender);
  const note = kind === 'note';
  const form = el[kind + '-form'];
  const readAddress = (select, partner) => {
    const entries = partner?.addresses || [];
    select.replaceChildren(new Option('未选择', ''), ...entries.map(item => new Option(item.address, item.id)));
    select.value = entries.find(item => item.is_default)?.id || (entries.length === 1 ? entries[0].id : '');
    select.parentElement.hidden = entries.length === 0;
    return entries;
  };
  senderSelect.replaceChildren(new Option('手动填写', ''), ...senders.map(item => new Option(item.name, item.id)));
  senderSelect.onchange = () => {
    const sender = senders.find(item => item.id === senderSelect.value);
    const addresses = readAddress(senderAddressSelect, sender);
    if (note) {
      senderName.value = sender?.name || '';
      senderName.closest('label').hidden = Boolean(sender);
      senderContact.closest('label').hidden = Boolean(sender);
    }
    senderAddressSelect.onchange = () => {
      const address = addresses.find(item => item.id === senderAddressSelect.value);
      const contacts = selectContacts(senderContactSelect, sender, address?.contact_id);
      senderContactSelect.onchange = () => {
        if (note) senderContact.value = contacts.find(item => item.id === senderContactSelect.value)?.name || '';
      };
      senderContactSelect.onchange();
    };
    senderAddressSelect.onchange();
  };
  senderSelect.value = senders.find(item => item.is_default_sender)?.id || '';
  if (senderSelect.value) senderSelect.onchange();
  else {
    senderContactSelect.parentElement.hidden = true;
    senderAddressSelect.parentElement.hidden = true;
  }
  section.dataset.generationPartners = '';
  form.querySelector('[data-generation-partners]')?.remove();
  form.querySelector('.template-generator-selects').after(section);
  if (note) form.loadMemory ??= setupDeliveryMemory();
  return () => {
    const company = companies.find(item => item.id === companySelect.value);
    const recipient = partners.find(item => item.id === company?.recipient_partner_id && item.is_recipient);
    form.readPartnerSelections = () => ({
      sender: senderSelect.value ? { id: senderSelect.value, addressId: senderAddressSelect.value, contactId: senderContactSelect.value } : null,
      recipient: recipient ? { id: recipient.id, addressId: addressSelect?.value, contactId: recipientContactSelect?.value } : null
    });
    if (note) {
      if (recipient) el['recipient-name'].value = recipient.name;
      return form.loadMemory(recipient);
    }
    const addresses = readAddress(addressSelect, recipient);
    addressSelect.onchange = () => {
      const address = addresses.find(item => item.id === addressSelect.value);
      selectContacts(recipientContactSelect, recipient, address?.contact_id);
    };
    addressSelect.onchange();
  };
}
