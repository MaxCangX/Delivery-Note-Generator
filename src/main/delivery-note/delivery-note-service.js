'use strict';

const fs = require('node:fs');
const path = require('node:path');
const { randomUUID } = require('node:crypto');
const { validateDeliveryNoteGeneration, ValidationError } = require('../../shared/contracts');
const { DEFAULT_TEMPLATE } = require('./default-template');
const { createModel, generateDeliveryNoteWorkbook } = require('./excel-generator');
const { generateMappedDeliveryWorkbook } = require('../template/delivery-template-generator');

const { businessParameters, resolveCustomer, getCustomerProfile } = require('../template/customer-profiles');

class DeliveryNoteService {
  constructor(database) { this.database = database; this.sessions = new Map(); }

  prepare(input) {
    const data = validateDeliveryNoteGeneration(input);
    // The built-in template has a UI identifier but no company_templates row.
    if (data.templateId === DEFAULT_TEMPLATE.id) data.templateId = null;
    const items = this.database.getDeliveryItemsByIds({ ids: data.itemIds, sourceOrder: true });
    if (items.length !== data.itemIds.length) throw new ValidationError('One or more selected records are missing or deleted', 'itemIds');
    const noteNumber = this.database.nextDeliveryNoteNumber(data.deliveryDate, false);
    data.partnerSnapshots = input.partnerSnapshots;
    const partnerId = data.companyId && this.database.getCompany(data.companyId)?.recipient_partner_id;
    if (partnerId && !data.partnerSnapshots?.recipient) {
      const partner = this.database.db.prepare('SELECT * FROM trading_partners WHERE id=? AND is_recipient=1 AND deleted_at IS NULL').get(partnerId);
      if (partner) data.partnerSnapshots = { ...data.partnerSnapshots, recipient: { id: partner.id, name: partner.name } };
    }
    const recipient = data.partnerSnapshots?.recipient;
    if (recipient) data.partnerSnapshots = { ...data.partnerSnapshots, recipient: {
      ...recipient, address: data.deliveryAddress, contact: data.recipientContact,
      phone: recipient.contact === data.recipientContact ? recipient.phone : ''
    } };
    const model = createModel({ noteNumber, ...data }, items, data.sheets, DEFAULT_TEMPLATE);
    const templateVersion=data.templateVersionId?this.database.generationVersion(data.templateVersionId):null;if(data.templateVersionId&&!templateVersion)throw new ValidationError('Template version not found','templateVersionId');
    resolveCustomer(this.database, data, items, templateVersion, data.recipientName);
    if (templateVersion?.mapping.profile) {
      model.business = businessParameters(templateVersion.mapping, input.business);
      model.business.context = {
        sender: data.partnerSnapshots?.sender || { name: data.senderName, contact: data.senderContact },
        recipient: data.partnerSnapshots?.recipient || { name: data.recipientName, contact: data.recipientContact, address: data.deliveryAddress },
        system: { deliveryDate: data.deliveryDate, noteNumber, generatedDate: new Intl.DateTimeFormat('sv-SE').format(new Date()) }
      };
      data.business = model.business;
      const profile = getCustomerProfile(templateVersion.mapping.profile);
      model.pageCount = profile.id === 'layoutC-delivery' ? Math.ceil(items.length / 10) : 1;
    }
    const sessionId = randomUUID(); this.sessions.set(sessionId, { data, items, model, templateVersion, createdAt: Date.now() }); this.prune();
    return { sessionId, preview: model };
  }

  getWorkbook(sessionId) {
    this.prune();
    const session = this.sessions.get(sessionId);
    if (!session) throw new ValidationError('预览已过期。', 'sessionId');
    session.workbook ??= session.templateVersion
      ? generateMappedDeliveryWorkbook(session.templateVersion, session.model)
      : generateDeliveryNoteWorkbook(session.model);
    return session.workbook;
  }

  async export(sessionId, targetPath) {
    const session = this.sessions.get(sessionId); if (!session) throw new ValidationError('Preview session expired', 'sessionId');
    if (typeof targetPath !== 'string' || path.extname(targetPath).toLowerCase() !== '.xlsx') throw new ValidationError('An .xlsx target is required', 'targetPath');
    const buffer = await this.getWorkbook(sessionId);
    const current = this.database.getDeliveryItemsByIds({ ids: session.data.itemIds, sourceOrder: true });
    if (JSON.stringify(current) !== JSON.stringify(session.items)) throw new ValidationError('产品记录已变更，请重新预览。', 'itemIds');
    const temporary = `${targetPath}.${randomUUID()}.tmp`;
    const replaced = `${targetPath}.${randomUUID()}.replaced`;
    let movedExisting = false; let finalized = false;
    try {
      fs.writeFileSync(temporary, buffer, { flag: 'wx' });
      const note = this.database.saveGeneratedDeliveryNote({ ...session, workbook: buffer, outputPath: targetPath, finalizeFile: () => {
        if (fs.existsSync(targetPath)) { fs.renameSync(targetPath, replaced); movedExisting = true; }
        fs.renameSync(temporary, targetPath); finalized = true;
      } });
      if (movedExisting) try { fs.unlinkSync(replaced); } catch { /* saved file and history are committed */ }
      this.sessions.delete(sessionId); return { note, path: targetPath };
    } catch (error) {
      try { fs.unlinkSync(temporary); } catch { /* nothing to clean */ }
      if (finalized) try { fs.unlinkSync(targetPath); } catch { /* preserve original error */ }
      if (movedExisting) try { fs.renameSync(replaced, targetPath); } catch { /* preserve original error */ }
      throw error;
    }
  }

  async rebuildWorkbook(noteId) {
    const note = this.database.getDeliveryNoteHistoryItem(noteId); if (!note) throw new ValidationError('Delivery note not found', 'noteId');
    const data = { noteNumber: note.note_number, deliveryDate: note.delivery_date, deliveryAddress: note.customer_address,
      recipientName: note.customer_name, recipientContact: note.recipient_contact, senderName: note.sender_name, senderContact: note.sender_contact };
    const items = note.items.map((entry) => entry.snapshot);
    const sheets = Object.fromEntries(note.items.map((entry) => [entry.snapshot.id, entry.snapshot.line?.sheets || 0]));
    const model = createModel(data, items, sheets, DEFAULT_TEMPLATE);model.business=note.info?.business;const versionId=note.template_version_id||note.info?.templateVersionId,version=versionId?this.database.getTemplateVersion(versionId):null;if (versionId && !version) throw new ValidationError('原始模板版本不可用。', 'templateVersionId');
    return version ? generateMappedDeliveryWorkbook(version, model) : generateDeliveryNoteWorkbook(model);
  }

  async reExport(noteId, targetPath) {
    const buffer = this.database.getGeneratedWorkbook('note', noteId) || await this.rebuildWorkbook(noteId);
    fs.writeFileSync(targetPath, buffer); return { path: targetPath };
  }

  prune() { const cutoff = Date.now() - 30 * 60 * 1000; for (const [id, session] of this.sessions) if (session.createdAt < cutoff) this.sessions.delete(id); }
}

module.exports = { DeliveryNoteService };
