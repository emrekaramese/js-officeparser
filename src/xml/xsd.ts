// Attribute values of XML Schema simple types.

/** Whether an xsd:boolean value is true: '1' or 'true', surrounding whitespace ignored (whitespace collapse). */
export function isTrue(value: string | undefined): boolean {
  const v = value?.trim()
  return v === '1' || v === 'true'
}

/**
 * Whether an ST_OnOff value (ECMA-376) is on: false only for 'false', '0' and 'off' (surrounding whitespace ignored);
 * true otherwise, absent included, as an on/off element written without its value is on.
 */
export function isOn(value: string | undefined): boolean {
  const v = value?.trim()
  return v !== 'false' && v !== '0' && v !== 'off'
}
