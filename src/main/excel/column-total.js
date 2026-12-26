'use strict';

const { ValidationError } = require('../../shared/contracts');

function sumColumn(values, field) {
  const populated = values.filter(value => value != null && value !== '');
  if (!populated.length) return null;
  const decimals = populated.map(value => {
    if (!['number', 'string'].includes(typeof value) || !String(value).trim() || !Number.isFinite(Number(value))) {
      throw new ValidationError('合计字段包含无法参与求和的值。', field);
    }
    const [mantissa, exponent = '0'] = Number(value).toString().split('e');
    const [integer, fraction = ''] = mantissa.split('.');
    return { digits: BigInt(integer + fraction), scale: fraction.length - Number(exponent) };
  });
  const scale = Math.max(...decimals.map(value => value.scale));
  const sum = decimals.reduce((result, value) => result + value.digits * 10n ** BigInt(scale - value.scale), 0n);
  const result = Number(sum.toString() + 'e' + -scale);
  if (!Number.isFinite(result)) throw new ValidationError('合计超出 Excel 数值范围。', field);
  return result;
}

module.exports = { sumColumn };
