import { DEFAULT_CASES, DONE, runCase } from './cases.ts'

describe('adversarial inputs under DEFAULT_LIMITS', () => {
  for (const c of DEFAULT_CASES) it.skipIf(c.task > DONE)(c.name, () => runCase(c, 'default'))
})
