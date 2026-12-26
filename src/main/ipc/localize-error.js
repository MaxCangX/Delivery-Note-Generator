'use strict';

const { t, field } = require('../../shared/zh-CN');

const exact = {
  'One or more selected records are missing or deleted': '部分已选明细已删除或不存在，请刷新后重试。',
  'Template version not found': '找不到模板版本。',
  'Template not found': '找不到模板。',
  'Active company template not found': '找不到该公司已启用的模板。',
  'Preview session expired': '送货单预览已过期，请重新生成预览。',
  'Label preview session expired': '标签预览已过期，请重新生成预览。',
  'Template import session expired': '模板导入已过期，请重新选择文件。',
  'Import session expired or was not found.': '导入已过期，请重新选择文件。',
  'Invalid import session.': '导入已失效，请重新选择文件。',
  'An .xlsx target is required': '请选择扩展名为 .xlsx 的保存文件。',
  'Delivery note not found': '找不到送货单。',
  'Label batch not found': '找不到标签批次。',
  'The selected file is not a readable .xlsx workbook': '无法读取此 .xlsx 工作簿。',
  'Only .xlsx templates are supported': '请使用 .xlsx 模板。',
  'Only .xlsx and .xls files are supported.': '请选择 .xlsx 或 .xls 文件。',
  'Template exceeds 20 MB': '模板大小不能超过 20 MB。',
  'External workbook links are not supported': '模板不支持外部工作簿链接。',
  'Templates containing formulas are not supported because formulas are untrusted': '出于安全考虑，模板不能包含公式。',
  'Workbook has no worksheet': '工作簿没有工作表。',
  'The workbook does not contain worksheets.': '工作簿没有工作表。',
  'Mapped worksheet no longer exists': '找不到映射配置所指向的工作表。',
  'Template has no safe detail expansion region': '模板没有可安全扩展的明细区域。',
  'Detail start and footer rows must define a safe expandable region': '请设置有效的明细起始行和页脚起始行，以便扩展明细。',
  'Product name and quantity columns are required': '请映射物料名称和数量两列。',
  'Detail column is invalid': '明细列配置无效。',
  'QR start and end cells are required': '请设置二维码区域的起始和结束单元格。',
  'Label block rows are invalid': '标签区域的行号无效。',
  'A source column cannot map to multiple fields': '一个来源列只能映射到一个字段。',
  'The selected file is empty.': '所选文件为空。',
  'The selected file exceeds the 25 MB limit.': '所选文件大小不能超过 25 MB。',
  'The file content does not match its Excel extension.': '文件内容与 Excel 扩展名不匹配。',
  'The workbook is damaged, encrypted, or not a supported Excel file.': '无法读取工作簿。文件可能损坏、加密或格式不受支持。',
  'Worksheet was not found.': '找不到工作表。',
  'Worksheet mapping cannot be saved.': '无法保存此工作表的映射。',
  'Map all required fields before saving.': '请先映射所有必填字段。',
  'No data rows were found.': '工作表中没有数据行。',
  'Required field mappings are incomplete.': '请补全必填字段的映射。',
  'There are no valid rows to import.': '没有可导入的有效明细。',
  'Backup file does not exist': '备份文件不存在。',
  'Selected file is not a valid SQLite database': '所选文件不是有效的 SQLite 数据库。',
  'Backup database failed integrity check': '备份数据库未通过完整性检查。',
  'Backup database contains broken relationships': '备份数据库中的关联记录不完整。',
  'Imported database failed integrity check': '恢复的数据库未通过完整性检查。'
};

function localizeError(error) {
  const message = error?.message || '';
  if (/^\p{Script=Han}/u.test(message)) return message;
  if (Object.hasOwn(exact, message)) return exact[message];
  if (error?.code === 'QR_CONTENT_TOO_LONG') {
    const size = message.match(/\((\d+)\/(\d+) UTF-8 bytes\)/);
    return size ? `二维码内容过长（${size[1]} / ${size[2]} 个 UTF-8 字节），请缩短相关字段。` : '二维码内容过长，请缩短相关字段。';
  }
  if (error?.code === 'QR_ENCODING_FAILED') return '无法生成二维码，请检查明细内容。';
  if (error?.code === 'QR_VERIFICATION_FAILED') return '二维码未通过读取验证，请尝试增大二维码尺寸。';
  if (error?.code === 'EACCES' || error?.code === 'EPERM' || error?.code === 'EBUSY') {
    return '无法访问文件。请关闭占用文件的程序，并检查文件和目录权限。';
  }
  if (error?.code === 'ENOSPC') return '磁盘空间不足，请释放空间后重试。';
  if (/^Backup database is incompatible:/.test(message)) return '备份数据库缺少必要的数据表，无法恢复。';
  if (/^Backup schema version \d+ is not compatible$/.test(message)) return '此备份的数据库结构版本与当前应用不兼容。';
  if (error?.code !== 'VALIDATION_ERROR') return t('internal');

  const name = field(error.field) || '输入内容';
  const count = message.match(/(?:between|contain) (\d+) (?:and|to) (\d+)/);
  if (count) return `${name}须在 ${count[1]} 至 ${count[2]} 之间。`;
  const limit = message.match(/^Workbook exceeds the ([\d,]+) row limit\.$/);
  if (limit) return `工作簿超过 ${limit[1]} 行的上限。`;
  if (/ are not supported in templates$/.test(message)) return '模板包含不支持的 Excel 功能，请另存为简化的工作簿后重试。';
  if (/^Merged range \S+ crosses the expansion boundary$/.test(message)) return '合并单元格跨越了明细扩展边界，请调整映射或模板。';
  if (/is required$/.test(message)) return `请填写${name}。`;
  if (/is too long$/.test(message)) return `${name}过长，请缩短后重试。`;
  if (/must be a positive number$/.test(message)) return `${name}必须为正数。`;
  if (/must be a non-negative (number|integer)$/.test(message)) return `${name}必须为非负${message.endsWith('integer') ? '整数' : '数'}。`;
  if (/must (use YYYY-MM-DD|be an Excel cell address)$/.test(message)) return `请检查${name}的格式。`;
  if (/^Invalid column for /.test(message)) return `${name}所映射的列无效。`;
  if (/Unknown system field/.test(message)) return '映射包含未知字段。';
  if (/must be unique$/.test(message)) return `${name}不能重复。`;
  if (/invalid|must be/.test(message)) return `${name}格式无效，请检查后重试。`;
  return t('validation');
}

module.exports = { localizeError };
