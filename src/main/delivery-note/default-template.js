'use strict';

const DEFAULT_TEMPLATE = Object.freeze({
  id: 'default-professional-cn',
  name: '专业中文送货单',
  rowsPerPage: 18,
  columns: [
    { header: '序号', key: 'sequence', width: 7 },
    { header: '物料编码', key: 'productCode', width: 16 },
    { header: '物料名称', key: 'productName', width: 25 },
    { header: '规格型号', key: 'specification', width: 20 },
    { header: '张数', key: 'sheets', width: 10 },
    { header: '数量', key: 'quantity', width: 12 },
    { header: '单位', key: 'unit', width: 9 },
    { header: '批次号', key: 'lotNumber', width: 16 }
  ]
});

module.exports = { DEFAULT_TEMPLATE };
