import { strict as assert } from 'node:assert'
import { describe, it } from 'node:test'
import { attachToParent } from '../lib/fragments.ts'

const makeLog = () => {
  const warnings: string[] = []
  const log: any = {
    step: async () => {},
    info: async () => {},
    warning: async (msg: string) => { warnings.push(msg) },
    error: async () => {},
    debug: async () => {}
  }
  return { log, warnings }
}

/** Stub recording the PATCH bodies; `refuse` makes data-fair answer 400 like it does for a published dataset. */
const fakeAxios = (refuse?: string) => {
  const patches: { url: string, body: any }[] = []
  const axios: any = {
    patch: async (url: string, body: any) => {
      if (refuse) {
        const err: any = new Error('Request failed with status code 400')
        err.response = { status: 400, data: refuse }
        throw err
      }
      patches.push({ url, body })
      return { data: {} }
    }
  }
  return { axios, patches }
}

describe('rattachement au jeu parent', () => {
  it('rattache un jeu autonome', async () => {
    const { axios, patches } = fakeAxios()
    const { log } = makeLog()
    assert.equal(await attachToParent(axios, { id: 'stops' }, 'meta', log), true)
    assert.deepEqual(patches, [{ url: 'api/v1/datasets/stops', body: { partOf: { type: 'dataset', id: 'meta' } } }])
  })

  it('ne refait rien sur un jeu déjà rattaché', async () => {
    const { axios, patches } = fakeAxios()
    const { log } = makeLog()
    assert.equal(await attachToParent(axios, { id: 'stops', partOf: { type: 'dataset', id: 'meta' } }, 'meta', log), true)
    assert.equal(patches.length, 0)
  })

  it('laisse en place un jeu rattaché à la main ailleurs', async () => {
    const { axios, patches } = fakeAxios()
    const { log, warnings } = makeLog()
    assert.equal(await attachToParent(axios, { id: 'stops', partOf: { type: 'application', id: 'app' } }, 'meta', log), false)
    assert.equal(patches.length, 0)
    assert.equal(warnings.length, 1)
  })

  it('avertit sans échouer quand data-fair refuse le rattachement', async () => {
    const { axios } = fakeAxios('a fragment cannot be published on a portal')
    const { log, warnings } = makeLog()
    assert.equal(await attachToParent(axios, { id: 'stops', title: 'Arrêts' }, 'meta', log), false)
    assert.match(warnings[0], /Arrêts.*published on a portal/)
  })
})
