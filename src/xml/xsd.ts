// Attribute values of XML Schema simple types.

/** Whether an xsd:boolean value is true: '1' or 'true', surrounding whitespace ignored (whitespace collapse). */
export function isTrue(value: string | undefined): boolean {
  const v = value?.trim()
  return v === '1' || v === 'true'
}
