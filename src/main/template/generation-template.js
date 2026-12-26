'use strict';

const { createHash } = require('node:crypto');
const { ValidationError } = require('../../shared/contracts');

function requireGenerationTemplate(database, input, kind) {
  const company = database.getCompany(input?.companyId ?? '');
  if (!company?.is_active) throw new ValidationError('请选择公司。', 'companyId');
  const versionId = input?.templateVersionId;
  if (!versionId) {
    const name = kind === 'label' ? '标签' : '送货单';
    const hasTemplates = database.listTemplates(company.id, kind).some(template => template.is_active);
    throw new ValidationError(hasTemplates ? '请选择模板。' : `该公司尚未上传${name}模板，请前往公司与模板上传。`, 'templateVersionId');
  }
  const version = database.getTemplateVersion(versionId);
  const template = version && database.getTemplate(version.template_id);
  if (!version?.is_supported || !template?.is_active || template.kind !== kind ||
      template.company_id !== company.id || template.current_version_id !== version.id) {
    throw new ValidationError('所选模板已变更或不可用，请重新选择。', 'templateVersionId');
  }
  if (createHash('sha256').update(version.workbook_blob).digest('hex') !== version.workbook_hash) {
    throw new ValidationError('原始模板校验失败，请检查保存的模板文件。', 'templateVersionId');
  }
  return version;
}

module.exports = { requireGenerationTemplate };
