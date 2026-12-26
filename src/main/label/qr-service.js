'use strict';
const QRCode=require('qrcode');const jsQR=require('jsqr');const {PNG}=require('pngjs');
const { mappedValue } = require('../template/mapped-values');
const { ValidationError } = require('../../shared/contracts');
const MAX_QR_BYTES=1800;
function buildQrPayload(label, selectedFields, businessValues = label) {
  if (Array.isArray(selectedFields)) {
    const fields = Object.fromEntries(selectedFields.map(field => {
      const value = mappedValue(businessValues, field);
      if (value == null || value === '') throw new ValidationError(`二维码必填字段缺失，请检查所选列。`, 'qrFields');
      return [field, value];
    }));
    return JSON.stringify({ schema: 'smart-delivery-label/v1', 字段: fields });
  }
  const metadata = { ...label.metadata };
  // The import snapshot is archival data and can exceed printed QR capacity.
  for (const key of ['sourceColumns', 'sourceProfile', 'sourceSheet', 'sourceRow']) delete metadata[key];
  const fields = {
    物料名称: label.productName, 规格型号: label.specification, 数量: label.quantity, 单位: label.unit,
    张数: label.sheets, 公司名称: label.companyName, 客户编码: label.customerCode,
    送货地址: label.deliveryAddress, 物料编码: label.productCode, 批次号: label.lotNumber,
    送货日期: label.deliveryDate, 单据编号: label.noteNumber, 来源批次: label.batchId, 扩展字段: metadata
  };
  for (const [key, value] of Object.entries(fields)) {
    if (value == null || value === '' || (typeof value === 'object' && Object.keys(value).length === 0)) delete fields[key];
  }
  return JSON.stringify({ schema: 'smart-delivery-label/v1', 字段: fields });
}
async function createVerifiedQr(content,size){const bytes=Buffer.byteLength(content,'utf8');if(bytes>MAX_QR_BYTES){const error=new Error(`QR content is too long for reliable printing (${bytes}/${MAX_QR_BYTES} UTF-8 bytes)`);error.code='QR_CONTENT_TOO_LONG';throw error}let buffer;try{buffer=await QRCode.toBuffer(content,{type:'png',errorCorrectionLevel:bytes>900?'L':'M',margin:4,width:size,color:{dark:'#000000',light:'#FFFFFF'}})}catch(error){const wrapped=new Error(`Unable to encode QR content: ${error.message}`);wrapped.code='QR_ENCODING_FAILED';throw wrapped}const png=PNG.sync.read(buffer);if(png.width!==png.height)throw new Error('Generated QR code is not square');let decoded=jsQR(new Uint8ClampedArray(png.data),png.width,png.height,{inversionAttempts:'dontInvert'});if (!decoded || decoded.data !== content) {
  const level = bytes > 900 ? 'L' : 'M';
  const modules = QRCode.create(content, { errorCorrectionLevel: level }).modules.size + 8;
  const fallback = await QRCode.toBuffer(content, { type: 'png', errorCorrectionLevel: level, margin: 4,
    scale: Math.max(3, Math.ceil(size / modules)) });
  const image = PNG.sync.read(fallback);
  decoded = jsQR(new Uint8ClampedArray(image.data), image.width, image.height, { inversionAttempts: 'dontInvert' });
  if (decoded?.data === content) return { buffer: fallback, width: image.width, height: image.height,
    decoded: decoded.data, dataUrl: `data:image/png;base64,${fallback.toString('base64')}` };
}
if(!decoded||decoded.data!==content){const error=new Error('Independent QR verification failed');error.code='QR_VERIFICATION_FAILED';throw error}return{buffer,width:png.width,height:png.height,decoded:decoded.data,dataUrl:`data:image/png;base64,${buffer.toString('base64')}`};}
module.exports={MAX_QR_BYTES,buildQrPayload,createVerifiedQr};
