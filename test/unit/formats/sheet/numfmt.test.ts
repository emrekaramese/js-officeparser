import {
  classifyNumFmt,
  GENERAL,
  MAX_PATTERNS,
  type NumFmt,
  numberCell,
  numberText,
  parsePattern,
  patternBudget,
  patternText,
  percentText,
  serialToIso,
} from '../../../../src/formats/sheet/numfmt.ts'

const fmt = (kind: NumFmt['kind'], decimals = 0): NumFmt => ({ kind, decimals })

describe('classifyNumFmt', () => {
  it.each([
    [0, 'number', 0],
    [1, 'number', 0],
    [3, 'number', 0],
    [49, 'number', 0],
    [59, 'number', 0],
    [9, 'percent', 0],
    [10, 'percent', 2],
    [67, 'percent', 0],
    [68, 'percent', 2],
    [14, 'date', 0],
    [15, 'date', 0],
    [16, 'date', 0],
    [17, 'date', 0],
    [22, 'date', 0],
    [27, 'date', 0],
    [31, 'date', 0],
    [36, 'date', 0],
    [50, 'date', 0],
    [58, 'date', 0],
    [71, 'date', 0],
    [81, 'date', 0],
    [18, 'time', 0],
    [21, 'time', 0],
    [32, 'time', 0],
    [33, 'time', 0],
    [45, 'time', 0],
    [47, 'time', 0],
    [75, 'time', 0],
    [46, 'duration', 0],
    [79, 'duration', 0],
  ] as const)('built-in id %i is %s (XLSX-05, X5)', (id, kind, decimals) => {
    expect(classifyNumFmt(id, undefined)).toMatchObject({ kind, decimals })
  })
  it('the code written for an id decides its kind, whatever the id; the table is for an id without a code', () => {
    expect([
      classifyNumFmt(60, 'yyyy-mm-dd'),
      classifyNumFmt(67, '0.000'),
      classifyNumFmt(71, '#,##0'),
      classifyNumFmt(75, '[h]:mm'),
      classifyNumFmt(14, '0.00'),
    ]).toEqual([fmt('date'), fmt('number'), fmt('number'), fmt('duration'), fmt('number')])
    expect([classifyNumFmt(60, undefined), classifyNumFmt(67, undefined), classifyNumFmt(71, undefined)]).toEqual([
      fmt('number'),
      fmt('percent'),
      fmt('date'),
    ])
  })
  it('the codes Excel writes for its own built-in ids keep their kind', () => {
    // Review Focus 3: a Turkish Excel writes the accounting formats 41\u201344 with their codes; 14 and 22 with theirs.
    const written: Array<[number, string, NumFmt['kind']]> = [
      [41, '_-* #,##0_-;\\-* #,##0_-;_-* "-"_-;_-@_-', 'number'],
      [42, '_-* #,##0\\ "₺"_-;\\-* #,##0\\ "₺"_-;_-* "-"\\ "₺"_-;_-@_-', 'number'],
      [43, '_-* #,##0.00_-;\\-* #,##0.00_-;_-* "-"??_-;_-@_-', 'number'],
      [44, '_-* #,##0.00\\ "₺"_-;\\-* #,##0.00\\ "₺"_-;_-* "-"??\\ "₺"_-;_-@_-', 'number'],
      [37, '#,##0 ;(#,##0)', 'number'],
      [14, 'm/d/yyyy', 'date'],
      [22, 'm/d/yyyy h:mm', 'date'],
      [9, '0%', 'percent'],
      [49, '@', 'number'],
    ]
    for (const [id, code, kind] of written) expect([id, classifyNumFmt(id, code).kind]).toEqual([id, kind])
    // A CJK built-in id written without a code is still a date or a time by the table.
    expect([classifyNumFmt(27, undefined), classifyNumFmt(32, undefined)]).toEqual([fmt('date'), fmt('time')])
  })
  it.each([
    ['yyyy-mm-dd', 'date', 0],
    ['d/m/yy h:mm', 'date', 0],
    ['mmm', 'date', 0],
    ['[$-41F]dd mmmm yyyy', 'date', 0],
    ['YYYY\\-MM\\-DD', 'date', 0],
    ['h:mm:ss AM/PM', 'time', 0],
    ['mm:ss', 'time', 0],
    ['hh:mm', 'time', 0],
    ['[h]:mm:ss', 'duration', 0],
    ['[mm]:ss', 'duration', 0],
    ['[SS]', 'duration', 0],
    ['0%', 'percent', 0],
    ['0.00%', 'percent', 2],
    ['#,##0.0%', 'percent', 1],
    ['0.0#%', 'percent', 2],
    ['"Year "0', 'number', 0],
    ['"d"0', 'number', 0],
    ['0"%"', 'number', 0],
    ['0\\%', 'number', 0],
    ['[Red]0.00', 'number', 0],
    ['[>=100]0;0.00', 'number', 0],
    ['0.00E+00', 'number', 0],
    ['#,##0 "₺"', 'number', 0],
    ['General', 'number', 0],
    ['@', 'number', 0],
    ['', 'number', 0],
    ['_(* #,##0_)', 'number', 0],
    ['0.00;[Red]-0.00%', 'number', 0],
    ['"Q"0;yyyy', 'number', 0],
    // East Asian era and Buddhist year codes: e, g and b are date codes.
    ['[$-ja-JP]ggge"年"m"月"d"日"', 'date', 0],
    ['bbbb', 'date', 0],
    ['[$-411]e.m.d', 'date', 0],
  ] as const)('custom code %j is %s (XLSX-06)', (code, kind, decimals) => {
    expect(classifyNumFmt(164, code)).toEqual({ kind, decimals })
  })
  it('an id outside the table without a code is a number', () => {
    expect([classifyNumFmt(23, undefined), classifyNumFmt(200, undefined), GENERAL]).toEqual([
      fmt('number'),
      fmt('number'),
      fmt('number'),
    ])
  })
  it('caps the decimals of a percent at 30', () => {
    expect(classifyNumFmt(164, `0.${'0'.repeat(500)}%`)).toEqual(fmt('percent', 30))
  })
  it.each([
    ['"a;b"0%', 'percent', 0],
    ['\\;0%', 'percent', 0],
    ['0."x"00%', 'percent', 2],
    ['0"%', 'number', 0],
    ['0\\', 'number', 0],
    ['[h', 'number', 0],
    ['0%[h;mm', 'percent', 0],
    ['[h;]:mm', 'number', 0],
  ] as const)('custom code %j is %s: quotes, escapes and unclosed groups (XLSX-06)', (code, kind, decimals) => {
    expect(classifyNumFmt(164, code)).toEqual({ kind, decimals })
  })
  it('returns shared frozen formats', () => {
    const f = classifyNumFmt(164, '0.0%')
    expect([
      Object.isFrozen(f),
      Object.isFrozen(GENERAL),
      f === classifyNumFmt(164, '#,##0.0%'),
      classifyNumFmt(9, undefined) === classifyNumFmt(164, '0%'),
      classifyNumFmt(14, undefined) === classifyNumFmt(164, 'yyyy'),
    ]).toEqual([true, true, true, true, true])
  })
})

describe('serialToIso (XLSX-30)', () => {
  it.each([
    [1, '1900-01-01'],
    [59, '1900-02-28'],
    [60, '1900-02-29'],
    [61, '1900-03-01'],
    [25569, '1970-01-01'],
    [45292, '2024-01-01'],
    [2958465, '9999-12-31'],
    [45292.75, '2024-01-01T18:00:00'],
    [45292.5000001, '2024-01-01T12:00:00'],
    [45292.999999999, '2024-01-02'],
    [60.5, '1900-02-29T12:00:00'],
  ])('1900 system: %d → %s', (serial, iso) => {
    expect(serialToIso(serial, false, 'date')).toBe(iso)
  })
  it.each([
    [0, '1904-01-01'],
    [1, '1904-01-02'],
    [43830, '2024-01-01'],
    [43830.25, '2024-01-01T06:00:00'],
    [2957003, '9999-12-31'],
  ])('1904 system: %d → %s', (serial, iso) => {
    expect(serialToIso(serial, true, 'date')).toBe(iso)
  })
  it.each([
    [0.5, '12:00:00'],
    [0, '00:00:00'],
    [45292.75, '18:00:00'],
    [0.999999999, '00:00:00'],
    [1 / 86400, '00:00:01'],
  ])('time: %d → %s', (serial, text) => {
    expect(serialToIso(serial, false, 'time')).toBe(text)
  })
  it.each([
    [0, false],
    [0.5, false],
    [-1, false],
    [2958466, false],
    [Number.NaN, false],
    [Number.POSITIVE_INFINITY, false],
    [-0.5, true],
    [2957004, true],
  ])('out of range: %d (1904: %s) → undefined', (serial, date1904) => {
    expect(serialToIso(serial, date1904, 'date')).toBeUndefined()
  })
  it('a serial that rounds to the second into the year 10000 is out of range as a date; its time is midnight', () => {
    // Below the first serial out of range (2,958,466; 2,957,004 in the 1904 system), but 10000-01-01 once rounded.
    expect([
      serialToIso(2958465.99999999, false, 'date'),
      serialToIso(2957003.99999999, true, 'date'),
      serialToIso(2958465.99999999, false, 'time'),
      numberCell(2958465.99999999, fmt('date'), false),
      numberCell(2957003.99999999, fmt('date'), true),
    ]).toEqual([
      undefined,
      undefined,
      '00:00:00',
      { value: 2958465.99999999, display: '2958465.99999999' },
      { value: 2957003.99999999, display: '2957003.99999999' },
    ])
  })
  it('a negative or huge time is out of range', () => {
    expect([
      serialToIso(-0.25, false, 'time'),
      serialToIso(1e308, false, 'time'),
      serialToIso(1e308, true, 'date'),
    ]).toEqual([undefined, undefined, undefined])
  })
})

it.each([
  [0.30000000000000004, '0.3'],
  [0.1 + 0.2, '0.3'],
  [1, '1'],
  [-2.5, '-2.5'],
  // biome-ignore lint/correctness/noPrecisionLoss: more digits than a double holds, as a document may write
  [123456789.123456789, '123456789.123457'],
  [1 / 3, '0.333333333333333'],
  [1e21, '1e+21'],
  [-0, '0'],
  // biome-ignore lint/correctness/noPrecisionLoss: more digits than a double holds, as a document may write
  [1234567890123456789, '1234567890123460000'],
  [1e-7, '1e-7'],
  [Number.MAX_VALUE, '1.7976931348623157e+308'],
  [5e-324, '5e-324'],
])('numberText(%d) is %s (XLSX-28, X1)', (n, text) => {
  expect(numberText(n)).toBe(text)
})

it.each([
  [0.19, 0, '19%'],
  [0.1234, 2, '12.34%'],
  [0.125, 0, '13%'],
  [-0.05, 0, '-5%'],
  [1, 0, '100%'],
  [0.07, 2, '7.00%'],
  [0, 1, '0.0%'],
  [Number.MAX_VALUE, 0, '1.7976931348623157e+308'],
])('percentText(%d, %i) is %s (XLSX-31)', (n, decimals, text) => {
  expect(percentText(n, decimals)).toBe(text)
})

it.each([
  [0.20005, 2, '20.01%'],
  [1.0005, 1, '100.1%'],
  [0.01005, 2, '1.01%'],
  [0.02675, 2, '2.68%'],
  [-0.20005, 2, '-20.01%'],
  [0.9995, 1, '100.0%'],
  [0.00005, 2, '0.01%'],
  [0.000049999, 2, '0.00%'],
  [0.135, 0, '14%'],
  [0.999999, 0, '100%'],
  [-0, 2, '0.00%'],
  [-1e-12, 2, '-0.00%'],
  [1e19, 0, '1e+21%'],
  [0.5, 30, '50.000000000000000000000000000000%'],
])('percentText(%d, %i) is %s: halves round away from zero on the decimal digits (XP-19)', (n, decimals, text) => {
  expect(percentText(n, decimals)).toBe(text)
})

it('numberCell gives the rows value and the text form together (XLSX-22, -30, -31, -32)', () => {
  expect([
    numberCell(0.30000000000000004, fmt('number'), false),
    numberCell(0.19, fmt('percent'), false),
    numberCell(45306, fmt('date'), false),
    numberCell(43830, fmt('date'), true),
    numberCell(0.75, fmt('time'), false),
    numberCell(1.5, fmt('duration'), false),
    numberCell(0.5, fmt('date'), false),
    numberCell(-3, fmt('date'), false),
  ]).toEqual([
    { value: 0.30000000000000004, display: '0.3' },
    { value: 0.19, display: '19%' },
    { value: '2024-01-15', display: '2024-01-15' },
    { value: '2024-01-01', display: '2024-01-01' },
    { value: '18:00:00', display: '18:00:00' },
    { value: 1.5, display: '1.5' },
    { value: 0.5, display: '0.5' },
    { value: -3, display: '-3' },
  ])
})

describe('parsePattern and patternText (XP-3)', () => {
  const shown = (code: string, n: number): string | undefined => {
    const pattern = parsePattern(code)
    return pattern === undefined ? undefined : patternText(n, pattern)
  }
  const ACCOUNTING = '_-* #,##0.00\\ "₺"_-;\\-* #,##0.00\\ "₺"_-;_-* "-"??\\ "₺"_-;_-@_-'

  it.each([
    ['0', 1234.5, '1235'],
    ['0', -0.4, '-0'],
    ['0.00', 1234.5, '1234.50'],
    ['#,##0', 1234567, '1,234,567'],
    ['#,##0', 999.5, '1,000'],
    ['#,##0', 0, '0'],
    ['#,##0.00', 1234.5, '1,234.50'],
    ['00000', 501, '00501'],
    ['00000', 123456, '123456'],
    ['00000', -42, '-00042'],
    ['0##########', 5321234567, '05321234567'],
    ['0##########', 12345, '012345'],
    ['0,000', 5, '0,005'],
    ['.00', 0.5, '.50'],
    ['#,##0.00\\ "TL"', 1234.5, '1,234.50 TL'],
    ['#,##0.00\\ "TL"', -5, '-5.00 TL'],
    ['"₺"#,##0.00', 99.9, '₺99.90'],
    ['"₺"#,##0.00', -99.9, '-₺99.90'],
    ['#,##0.00 [$₺-41F]', 1234.5, '1,234.50 ₺'],
    ['[$€-407] #,##0.00', 1234.5, '€ 1,234.50'],
    ['[$-409]0.00', 1234.5, '1234.50'],
    ['[Red]0.00', 1, '1.00'],
    ['0.0" kg"', 12.25, '12.3 kg'],
    ['0" %"', 19, '19 %'],
    ['0.00 €', 1.5, '1.50 €'],
    ['0.00_)', 1.5, '1.50'],
    ['(0)', 5, '(5)'],
  ] as const)('%j writes %d as %j', (code, n, text) => {
    expect(shown(code, n)).toBe(text)
  })

  it('uses the section for negative numbers and for zero when the code has them', () => {
    expect([shown('#,##0.00;[Red]-#,##0.00', -1234.5), shown('#,##0.00;(#,##0.00)', -1234.5)]).toEqual([
      '-1,234.50',
      '(1,234.50)',
    ])
    expect([shown('#,##0.00;(#,##0.00)', 1234.5), shown('#,##0.00;(#,##0.00)', 0)]).toEqual(['1,234.50', '0.00'])
    expect([shown('+0;-0;0', 5), shown('+0;-0;0', -5), shown('+0;-0;0', 0)]).toEqual(['+5', '-5', '0'])
    expect([shown(ACCOUNTING, 1234.5), shown(ACCOUNTING, -1234.5)]).toEqual(['1,234.50 ₺', '-1,234.50 ₺'])
    expect(shown('"$"#,##0.00_);[Red]\\("$"#,##0.00\\)', -1234.5)).toBe('($1,234.50)')
    // -0 takes the zero section; a negative number that rounds to zero keeps the negative one.
    expect([shown('0;-0;"z"0', -0), shown('0;(0)', -0.4), shown('0.00;(0.00)', -0.001)]).toEqual([
      'z0',
      '(0)',
      '(0.00)',
    ])
  })

  // Decision 20: the text has no color, so a sign that only a color shows becomes a '-'.
  it('writes a minus before a negative number whose section shows its sign only by color', () => {
    expect([
      shown('0.00;[Red]0.00', -1234.1),
      shown('"$"#,##0.00;[Red]"$"#,##0.00', -5),
      shown('0.00;0.00', -1),
      shown('#,##0;[Red]#,##0', -42),
      shown('0.00;0.00;"zero"', -1),
      // Rounded to zero, as a one-section code writes it.
      shown('0.00;[Red]0.00', -0.001),
    ]).toEqual(['-1234.10', '-$5.00', '-1.00', '-42', '-1.00', '-0.00'])
    // A section that writes its own '-', quoted or not, before or after the digits, or parentheses keeps it: one sign.
    expect([
      shown('#,##0;(#,##0)', -1234),
      shown('0;-0', -5),
      shown('0;"-"0', -5),
      shown('0;\\-0', -5),
      shown('0;0-', -5),
      shown('#,##0.00;[Red]-#,##0.00', -1234.5),
    ]).toEqual(['(1,234)', '-5', '-5', '-5', '5-', '-1,234.50'])
    // A '-' that aligns (_-), fills (*-) or names a locale ([$-409]) writes nothing: the section gets the minus.
    expect([shown('0;_-0', -5), shown('0;*-0', -5), shown('0;[$-409]0', -5), shown('0;0_-', -5)]).toEqual([
      '-5',
      '-5',
      '-5',
      '-5',
    ])
    // A positive number and zero are written as before; the zero section gets no sign.
    expect([shown('0.00;[Red]0.00', 1), shown('0.00;[Red]0.00', 0), shown('0;0;"z"0', 0), shown('0;0;0', -0)]).toEqual([
      '1.00',
      '0.00',
      'z0',
      '0',
    ])
  })

  it('counts a dash of any kind, parentheses around the number and CR or DR as the sign a negative section writes', () => {
    // Plan 16 decision 22. A dash or minus sign of any kind, before or after the digits, quoted or escaped: one sign.
    const dashes = ['-', '\u2212', '\u2012', '\u2013', '\u2014', '\u2015', '\uFE63', '\uFF0D']
    expect(dashes.map((d) => shown(`0;"${d}"0`, -5))).toEqual(dashes.map((d) => `${d}5`))
    expect([shown('0;0"\u2212"', -5), shown('#,##0;\\\u2013#,##0', -1234), shown('0;"[\u2212]"0', -5)]).toEqual([
      '5\u2212',
      '\u20131,234',
      '[\u2212]5',
    ])
    // Parentheses around the number: a '(' before the digits left open and a ')' after them not opened (decision 27).
    expect([
      shown('0;"$"(0)', -5),
      shown('0;(0)" USD"', -5),
      shown('_(* #,##0_);_(* (#,##0);_(* "-"_)', -1234),
    ]).toEqual(['$(5)', '(5) USD', '(1,234)'])
    // A parenthesis on one side only, or both after the digits, is text: the section gets the minus.
    expect([shown('0;0" (approx.)"', -5), shown('0;0\\)', -5), shown('0;"("0', -5), shown('0;"()"0', -5)]).toEqual([
      '-5 (approx.)',
      '-5)',
      '-(5',
      '-()5',
    ])
    // CR or DR as a word of its own, in any case, before or after the digits.
    expect([
      shown('0;0" CR"', -5),
      shown('#,##0.00;#,##0.00" DR"', -1234.5),
      shown('0;"cr "0', -5),
      shown('0;0"Dr."', -5),
      shown('0;0" (CR)"', -5),
      shown('0;0"CR"', -5),
    ]).toEqual(['5 CR', '1,234.50 DR', 'cr 5', '5Dr.', '5 (CR)', '5CR'])
    // Inside a word, CR and DR are text.
    expect([
      shown('0;0" CRATES"', -5),
      shown('0;0" ACCR"', -5),
      shown('0;0" DR2"', -5),
      shown('0;0" CRé"', -5),
      shown('0;"ÉDR "0', -5),
    ]).toEqual(['-5 CRATES', '-5 ACCR', '-5 DR2', '-5 CRé', '-ÉDR 5'])
    // A combining mark belongs to the letter before it: R with an acute accent written as R and U+0301 is not R.
    expect([shown('0;0" CR\u0301"', -5), shown('0;"E\u0301DR "0', -5), shown('0;0" CR \u0301"', -5)]).toEqual([
      '-5 CR\u0301',
      '-E\u0301DR 5',
      '5 CR \u0301',
    ])
    // A '-' that aligns, fills or names a locale still writes nothing; a hyphen (U+2010) is not a minus sign.
    expect([shown('0;_-0', -5), shown('0;*-0', -5), shown('0;[$-409]0', -5), shown('0;"\u2010"0', -5)]).toEqual([
      '-5',
      '-5',
      '-5',
      '-\u20105',
    ])
  })

  it('counts parentheses as the sign only when a ( left open before the number meets a ) not opened after it', () => {
    // Plan 16 decision 27. Parentheses that close before the digits or open after them are text, even on both sides.
    expect([
      shown('0;"(USD) "0" (approx.)"', -5),
      shown('0;"(a)"0', -5),
      shown('0;0"(b)"', -5),
      shown('0;"(a)"0"(b)"', -5),
      shown('0;")"0"("', -5),
    ]).toEqual(['-(USD) 5 (approx.)', '-(a)5', '-5(b)', '-(a)5(b)', '-)5('])
    // Each half on its own: a ( closed before the digits, or a ) opened after them, does not enclose the number; a )
    // before any ( in the text before the digits closes nothing.
    expect([shown('0;"(a) "0")"', -5), shown('0;(0" (n)"', -5), shown('0;")("0")"', -5)]).toEqual([
      '-(a) 5)',
      '-(5 (n)',
      ')(5)',
    ])
    // A ( that the text before the digits leaves open and a ) that the text after them has not opened enclose the
    // number, whatever else the two texts hold.
    expect([
      shown('#,##0;(#,##0)', -1234),
      shown('0;(0)', -5),
      shown('0;"$"(0)', -5),
      shown('0;(0)" USD"', -5),
      shown('0;(0" USD)"', -5),
      shown('0;"(USD "0")"', -5),
      shown('0;"(a)("0")"', -5),
      shown('0;"("0"(b))"', -5),
      shown('0;"(("0"))"', -5),
      shown('_(* #,##0_);_(* (#,##0);_(* "-"_)', -1234),
    ]).toEqual(['(1,234)', '(5)', '$(5)', '(5) USD', '(5 USD)', '(USD 5)', '(a)(5)', '(5(b))', '((5))', '(1,234)'])
  })

  it('reads ? as #: a digit only where there is one', () => {
    expect([shown('??0', 5), shown('??0', 0), shown('#,??0', 12345), shown('?.00', 0.5)]).toEqual([
      '5',
      '0',
      '12,345',
      '.50',
    ])
  })

  // Review Focus 4
  it('rounds as Excel does and never writes a number without a digit', () => {
    expect([
      shown('0.00', 1.005),
      shown('0.00', 2.675),
      shown('0.00', 0.005),
      shown('0', 2.5),
      shown('0', -2.5),
    ]).toEqual(['1.01', '2.68', '0.01', '3', '-3'])
    expect([shown('0.00', -0.001), shown('0.00', 1e-7)]).toEqual(['-0.00', '0.00'])
    // Past the 15th significant digit the decimals are zeros, not the digits of the binary value.
    expect(shown(`0.${'0'.repeat(14)}`, 1159.475)).toBe('1159.47500000000000')
    // No digit to write: the caller writes the plain number.
    for (const [code, n] of [
      ['#', 0],
      ['#,###', 0],
      ['0;-0;;@', 0],
      ['0.00;-0.00;"zero"', 0],
      [ACCOUNTING, 0],
      ['"x"', 1],
      [';;;', 1],
    ] as const)
      expect(shown(code, n), code).toBeUndefined()
    // Past 15 integer digits, and for a value that is not finite, the plain number is written.
    expect(shown('#,##0.00', 999999999999999)).toBe('999,999,999,999,999.00')
    for (const n of [1e15, Number.POSITIVE_INFINITY, Number.NaN]) expect(shown('#,##0.00', n)).toBeUndefined()
  })

  it.each([
    'General',
    '@',
    '0.0#',
    '#.##',
    '#,##0,',
    '#,##0,,"M"',
    '0.00E+00',
    '##0.0E+0',
    '# ?/?',
    '# ??/??',
    '[>=100]"hi";"lo"',
    '[<1000]0;0.0',
    '000-000-0000',
    '(###) ###-####',
    '0%',
    '[DBNum1]0',
    '0 TL',
    '0;0;0;@;0',
    '[Red',
    '0.0.0',
    ',0',
    '0.,0',
    '0 0',
    'General;[Red]-General',
    // What gives nothing ends the placeholders too: 0_)0 has a second group of them.
    '0_)0',
    '0[Red]0',
    // A bracket left open, in the text section too, and a numeral system in any case.
    '0;0;0;[Red',
    '[dbnum1]0',
    '[natNum2]0',
  ])('%j has no pattern', (code) => {
    expect(parsePattern(code)).toBeUndefined()
  })

  it('reads quoted text, escapes and brackets whole: a ";" inside them does not end a section', () => {
    expect([shown('0" a;b"', 5), shown('0\\;;(0)', 5), shown('0\\;;(0)', -5), shown('[$a;b]0', 5)]).toEqual([
      '5 a;b',
      '5;',
      '(5)',
      'a;b5',
    ])
    // An unclosed quote runs to the end of the code; a last '\', '_' or '*' gives nothing.
    expect([shown('0" kg;0', 5), shown('0" kg;0', -5), shown('0\\', 5), shown('0_', 5), shown('0*', 5)]).toEqual([
      '5 kg;0',
      '-5 kg;0',
      '5',
      '5',
      '5',
    ])
    // The character after '\', '_' or '*' is a whole character, one outside the Basic Multilingual Plane too.
    expect([shown('_😀0', 5), shown('*😀0', 5), shown('\\😀0', 5), shown('0\\😀', 5)]).toEqual(['5', '5', '😀5', '5😀'])
    // A '.' without a decimal after it has no pattern: Excel writes the point, the pattern could not.
    expect([parsePattern('0.'), parsePattern('0." kg"')]).toEqual([undefined, undefined])
  })

  it('bounds what a pattern holds: 64 characters of text on a side, 64 integer placeholders, 30 decimals', () => {
    expect(shown(`"${'a'.repeat(64)}"0`, 1)).toBe(`${'a'.repeat(64)}1`)
    expect(parsePattern(`"${'a'.repeat(65)}"0`)).toBeUndefined()
    expect(shown('0'.repeat(64), 1)).toBe(`${'0'.repeat(63)}1`)
    expect(parsePattern('0'.repeat(65))).toBeUndefined()
    expect(shown(`0.${'0'.repeat(30)}`, 1)).toBe(`1.${'0'.repeat(30)}`)
    expect(parsePattern(`0.${'0'.repeat(31)}`)).toBeUndefined()
  })

  it('gives the frozen parts of a pattern', () => {
    const pattern = parsePattern('#,##0.00\\ "TL";(0)')
    expect(pattern).toEqual({
      positive: { prefix: '', suffix: ' TL', integer: '###0', decimals: 2, grouping: true, digits: true },
      negative: { prefix: '(', suffix: ')', integer: '0', decimals: 0, grouping: false, digits: true },
      zero: undefined,
    })
    expect([Object.isFrozen(pattern), Object.isFrozen(pattern?.positive)]).toEqual([true, true])
  })
})

describe('classifyNumFmt with a pattern budget (XP-3)', () => {
  it('gives a number format the pattern of the code the file wrote, while the budget lasts', () => {
    const budget = patternBudget()
    expect(budget).toEqual({ left: MAX_PATTERNS })
    const fmt = classifyNumFmt(164, '#,##0.00', budget)
    expect(fmt).toEqual({ kind: 'number', decimals: 0, pattern: parsePattern('#,##0.00') })
    expect([Object.isFrozen(fmt), budget.left]).toEqual([true, MAX_PATTERNS - 1])
    // Without a budget, and for a date, a percentage or a code that has no pattern, nothing is spent.
    expect(classifyNumFmt(164, '#,##0.00')).toEqual({ kind: 'number', decimals: 0 })
    for (const code of ['yyyy-mm-dd', '0.00%', '0.00E+00'])
      expect(classifyNumFmt(164, code, budget).pattern).toBeUndefined()
    // Nor for a code whose sections cannot write a digit: its pattern would never be used.
    for (const code of [';;;', '"x"', '[Red]', '"-";"-"'])
      expect(classifyNumFmt(164, code, budget).pattern).toBeUndefined()
    expect(budget.left).toBe(MAX_PATTERNS - 1)
  })
  it('holds at most MAX_PATTERNS patterns for one styles part; a format past them shows the plain number', () => {
    const budget = patternBudget()
    let patterns = 0
    for (let i = 0; i < 600; i++) if (classifyNumFmt(200 + i, `0" u${i}"`, budget).pattern !== undefined) patterns++
    expect([MAX_PATTERNS, patterns, budget.left]).toEqual([512, 512, 0])
  })
  it('the built-in formats 1 to 4 have their patterns; currency and accounting ones have none without a code', () => {
    expect([1, 2, 3, 4].map((id) => numberCell(1234.5, classifyNumFmt(id, undefined), false).display)).toEqual([
      '1235',
      '1234.50',
      '1,235',
      '1,234.50',
    ])
    for (const id of [0, 5, 6, 7, 8, 37, 38, 39, 40, 41, 42, 43, 44, 49])
      expect(classifyNumFmt(id, undefined).pattern, String(id)).toBeUndefined()
    const written = '_-* #,##0.00\\ "₺"_-;\\-* #,##0.00\\ "₺"_-;_-* "-"??\\ "₺"_-;_-@_-'
    expect(numberCell(1234.5, classifyNumFmt(44, written, patternBudget()), false).display).toBe('1,234.50 ₺')
  })
})
it('numberCell writes a number by its pattern and keeps the number as the value', () => {
  const fmt = classifyNumFmt(164, '#,##0.00\\ "TL"', patternBudget())
  expect([
    numberCell(1234.5, fmt, false),
    numberCell(1e15, fmt, false),
    numberCell(0, classifyNumFmt(164, '#', patternBudget()), false),
  ]).toEqual([
    { value: 1234.5, display: '1,234.50 TL' },
    { value: 1e15, display: '1000000000000000' },
    { value: 0, display: '0' },
  ])
})
