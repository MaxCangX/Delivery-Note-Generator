'use strict';

(() => {
  const locale = 'zh-CN';
  const messages = {
    delivery: '总表数据管理',
    import: 'Excel 导入',
    notes: '送货单',
    labels: '标签管理',
    templates: '公司与模板',
    database: '数据库管理',
    settings: '设置',
    history: '历史记录',
    about: '关于软件',
    generateNote: '生成送货单',
    generateLabels: '生成标签',
    reexport: '重新导出',
    backup: '备份数据库',
    restore: '恢复数据库',
    recycle: '回收站',
    cancel: '取消',
    confirm: '确认',
    continue: '继续',
    loading: '正在加载…',
    selected: '已选择 {count} 条明细',
    pages: '第 {page} / {total} 页',
    databaseHealthy: '本地数据库 · 结构版本 {version} · 正常',
    databaseUnhealthy: '本地数据库 · 结构版本 {version} · 需检查',
    startupFailure: '无法初始化本地数据库。请检查数据目录是否可访问。',
    internal: '操作未能完成。请重试，或查看诊断日志。',
    validation: '输入有误，请检查填写内容。',
    forbidden: '此窗口无权执行该操作。',
    conflict: '已存在使用相同唯一值的记录。',
    duplicateImport: '此文件曾经导入，请确认是否再次完整导入。',
    selectWorkbook: '选择 Excel 工作簿',
    excelWorkbook: 'Excel 工作簿',
    databaseFile: 'SQLite 数据库',
    replaceDatabase: '确认替换本地数据库？',
    replaceWarning: '恢复备份将覆盖当前使用的本地数据库。',
    replaceDetail: '替换前会自动创建一份回滚备份。',
    mappingRequired: '必填字段尚未映射。',
    valueRequired: '必填值为空或格式无效。',
    invalidQuantity: '数量必须为正数。',
    invalidDate: '无法识别日期格式。',
    duplicateRow: '与先前的明细重复。',
    templateFirstSheet: '只填写第一个工作表，其余工作表会保留。',
    templateDetail: '无法识别明细区域或页脚，请手动配置字段映射。',
    templateQr: '无法识别二维码区域，请手动配置字段映射。',
    edit: '编辑',
    delete: '删除',
    restored: '恢复',
    localUser: '本地用户',
    builtInLabel: '专业仓储物流标签',
    builtInNote: '专业中文送货单'
  };
  const fields = {
    ...Object.fromEntries(typeof module === 'object' ? require('./master-fields') : globalThis.masterFields),
    productionBatch: '生产批次', productionDate: '生产日期', batchNumber: '批次号', productSerial: '序号',
    materialCoil: '材料钢卷号', remark: '备注', pcs: '数量（PCS）', heatOrBatch: '炉号/批次号',
    weight: '重量', labelDate: '标签日期', supplier: '供应商', vendor: '厂商名称', companyName: '公司名称',
    contactPerson: '联系人', phone: '联系电话', receiverName: '收货单位名称', noteNumber: '单据编号',
    date: '送货日期', generatedDate: '生成日期', totalQuantity: '数量合计', totalSheets: '张数合计',
    customerName: '公司名称', customerCode: '客户编码', productName: '物料名称',
    productCode: '物料编码', quantity: '数量', unit: '单位', lotNumber: '批次号',
    deliveryDate: '送货日期', deliveryAddress: '送货地址', mapping: '字段映射',
    sheetName: '工作表名称', itemIds: '所选明细', ids: '所选记录',
    senderName: '送货单位名称', senderContact: '送货经手人', recipientName: '收货单位',
    recipientContact: '收货经手人', labelWidth: '标签宽度', labelHeight: '标签高度',
    qrSize: '二维码尺寸', file: '文件', name: '名称', address: '地址',
    contact: '联系人', sheets: '张数', dateFrom: '开始日期', dateTo: '结束日期'
  };
  const number = (value, useGrouping = true) =>
    new Intl.NumberFormat(locale, { useGrouping, maximumFractionDigits: 20 }).format(value);
  const t = (key, values = {}) => messages[key].replace(/\{(\w+)\}/g, (_, name) =>
    typeof values[name] === 'number' ? number(values[name]) : String(values[name] ?? ''));
  function date(value, pattern = 'YYYY-MM-DD') {
    if (!value) return '';
    const dateOnly = /^\d{4}-\d{2}-\d{2}$/.test(value);
    const parsed = new Date(value);
    if (!Number.isFinite(parsed.valueOf())) return String(value);
    const options = { year: 'numeric', month: '2-digit', day: '2-digit' };
    if (dateOnly) options.timeZone = 'UTC';
    else Object.assign(options, { hour: '2-digit', minute: '2-digit', second: '2-digit', hourCycle: 'h23' });
    const parts = Object.fromEntries(new Intl.DateTimeFormat(locale, options)
      .formatToParts(parsed).map(({ type, value }) => [type, value]));
    const day = [parts.year, parts.month, parts.day].join(pattern === 'YYYY/MM/DD' ? '/' : '-');
    return dateOnly ? day : `${day} ${parts.hour}:${parts.minute}:${parts.second}`;
  }
  const resource = { locale, t, date, number, field: key => Object.hasOwn(fields, key) ? fields[key] : '' };
  if (typeof module === 'object') module.exports = resource;
  else globalThis.zhCN = resource;
})();
