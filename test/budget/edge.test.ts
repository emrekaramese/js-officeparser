import { DONE, EDGE_CASES, runCase } from './cases.ts'

describe('adversarial inputs under EDGE_LIMITS', () => {
  for (const c of EDGE_CASES) it.skipIf(c.task > DONE)(c.name, () => runCase(c, 'edge'))
})
