'use strict';

const masterFields = Object.freeze([
  ["erpMaterialCode","ERP物料编码"],
  ["usagePartNumber","用途-产品件号"],
  ["materialCode","物料编码"],
  ["partNumber","零件号"],
  ["productName","物料名称"],
  ["materialReference","物料代码"],
  ["material","材质"],
  ["thickness","厚"],
  ["width","宽"],
  ["length","长"],
  ["specification","规格型号"],
  ["coilNumber","钢卷号/捆包号"],
  ["heatNumber","炉号"],
  ["quantity","数量"],
  ["netWeight","净重"],
  ["grossWeight","毛重"],
  ["unit","单位"],
  ["sheetCount","张数"],
  ["steelMill","钢厂"],
  ["contractNumber","执行合同号"],
  ["purchaseOrder","采购单号"],
  ["warehouse","仓库"],
  ["destination","配送地点"],
  ["inspectionTime","报验时间"],
  ["inspectionResult","检验结果"],
  ["inspector","检验员"]
].map(Object.freeze));

if (typeof module === 'object') module.exports = masterFields;
else globalThis.masterFields = masterFields;
