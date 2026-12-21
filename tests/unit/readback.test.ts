import assert from 'node:assert/strict'
import { describe, it } from 'node:test'
import { DefaultParse } from '@pnp/queryable'
import { DefaultHeaders, DefaultInit, spfi } from '@pnp/sp'
import '@pnp/sp/presets/all'
import { apply } from '../../debug/lib/apply'
import { ISiteConnection } from '../../debug/lib/connect'
import { readSite } from '../../debug/lib/readback/site'

const site = 'https://contoso.sharepoint.com/sites/demo/sub'

/**
 * A connection whose requests never leave the process: each is recorded as `METHOD path` (below
 * the web, with its query) and answered by `respond` (an empty object when it returns undefined).
 *
 * @param respond - The answer for a request
 */
function offline(
  respond: (request: string) => any
): { conn: ISiteConnection; sent: string[] } {
  const sent: string[] = []
  const sp = spfi(site).using(
    DefaultHeaders(),
    DefaultInit(),
    DefaultParse(),
    (instance) => {
      instance.on.send.replace(async (url: URL, init: any) => {
        const method =
          new Headers(init.headers || {}).get('X-HTTP-Method') || init.method
        const request = `${method} ${decodeURIComponent(
          url.toString().slice(site.length + 1)
        )}`
        sent.push(request)
        const answer = respond(request)
        return new Response(
          JSON.stringify(answer === undefined ? {} : answer),
          {
            status: 200,
            headers: { 'Content-Type': 'application/json' }
          }
        )
      })
      return instance
    }
  )
  const conn = ({
    url: site,
    sp,
    get web() {
      return sp.web
    },
    context: {
      pageContext: {
        site: { absoluteUrl: 'https://contoso.sharepoint.com/sites/demo' },
        web: { absoluteUrl: site, serverRelativeUrl: '/sites/demo/sub' }
      }
    },
    mode: 'cookies'
  } as unknown) as ISiteConnection
  return { conn, sent }
}

const features = (...ids: string[]) => ids.map((id) => ({ DefinitionId: id }))

describe('readSite: features', () => {
  it("reads the site collection's active features, by bare lower-case id, without writing", async () => {
    const { conn, sent } = offline((request) =>
      request.startsWith('GET _api/site/features')
        ? features(
            '9E14D30C-1E0D-4C8C-8DCB-A8D29F7D4C15',
            '{A7A2793E-67CD-4DC1-9FD0-43F61581207A}'
          )
        : features('b0b2a0a5-0000-0000-0000-000000000001')
    )
    const state = await readSite(conn, { siteFeatures: true })

    assert.deepEqual(sent, ['GET _api/site/features?$select=DefinitionId'])
    assert.deepEqual(state.siteFeatures, [
      '9e14d30c-1e0d-4c8c-8dcb-a8d29f7d4c15',
      'a7a2793e-67cd-4dc1-9fd0-43f61581207a'
    ])
    assert.equal(state.features, undefined)
  })

  it('reads each scope from its own collection', async () => {
    const { conn, sent } = offline((request) =>
      request.startsWith('GET _api/site/features')
        ? features('AAAA0000-0000-0000-0000-000000000001')
        : features('BBBB0000-0000-0000-0000-000000000002')
    )
    const state = await readSite(conn, { features: true, siteFeatures: true })

    assert.deepEqual(sent, [
      'GET _api/web/features?$select=DefinitionId',
      'GET _api/site/features?$select=DefinitionId'
    ])
    assert.deepEqual(state.features, ['bbbb0000-0000-0000-0000-000000000002'])
    assert.deepEqual(state.siteFeatures, [
      'aaaa0000-0000-0000-0000-000000000001'
    ])
  })
})

describe('apply: site-scoped features', () => {
  const template = () => ({
    Features: [
      { id: '9e14d30c-1e0d-4c8c-8dcb-a8d29f7d4c15', scope: 'site' },
      { id: 'b0b2a0a5-0000-0000-0000-000000000001' }
    ]
  })

  it('leaves them out unless asked: the site collection is beyond the target web', async () => {
    const { conn, sent } = offline((request) =>
      request.startsWith('GET') ? [] : undefined
    )
    const result = await apply(conn, template(), { handlers: ['Features'] })

    assert.equal(result.error, undefined)
    assert.deepEqual(result.skippedSiteFeatures, [
      '9e14d30c-1e0d-4c8c-8dcb-a8d29f7d4c15'
    ])
    assert.deepEqual(
      sent.filter((request) => request.includes('/features')),
      [
        'GET _api/web/features?$select=DefinitionId',
        'POST _api/web/features/add'
      ]
    )
  })

  it('applies them with siteFeatures', async () => {
    const { conn, sent } = offline((request) =>
      request.startsWith('GET') ? [] : undefined
    )
    const result = await apply(conn, template(), {
      handlers: ['Features'],
      siteFeatures: true
    })

    assert.equal(result.error, undefined)
    assert.deepEqual(result.skippedSiteFeatures, [])
    assert.deepEqual(
      sent.filter((request) => request.includes('/features')),
      [
        'GET _api/site/features?$select=DefinitionId',
        'POST _api/site/features/add',
        'GET _api/web/features?$select=DefinitionId',
        'POST _api/web/features/add'
      ]
    )
  })
})
