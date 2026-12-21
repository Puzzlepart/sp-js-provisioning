import assert from 'node:assert/strict'
import { describe, it } from 'node:test'
import { LogLevel } from '@pnp/logging'
import { Features } from '../../src/handlers/features'
import { captureLogs } from '../helpers/logs'
import { createWireWeb } from '../helpers/transport'

const followingContent = 'a7a2793e-67cd-4dc1-9fd0-43f61581207a'

/**
 * A fake web whose features are active as given, recording each add and remove.
 *
 * @param active - The active feature ids
 * @param calls - Where each call is recorded
 */
function webWith(active: string[], calls: string[]): any {
  const collection: any = async () => active.map((id) => ({ DefinitionId: id }))
  collection.select = () => collection
  collection.add = async (id: string, force: boolean) => {
    calls.push(`add ${id} ${force}`)
  }
  collection.remove = async (id: string, force: boolean) => {
    calls.push(`remove ${id} ${force}`)
  }
  return { features: collection }
}

describe('Features', () => {
  it('leaves a feature already in the requested state alone', async () => {
    // SharePoint answers 500 to activating an active feature and 400 to
    // deactivating an inactive one: re-applying a template stopped here.
    const calls: string[] = []
    await new Features({}).ProvisionObjects(
      webWith([followingContent.toUpperCase()], calls),
      [
        { id: `{${followingContent}}`, deactivate: false, force: false },
        {
          id: 'b0b2a0a5-0000-0000-0000-000000000001',
          deactivate: true,
          force: false
        }
      ]
    )

    assert.deepEqual(calls, [])
  })

  it('activates an inactive feature and deactivates an active one', async () => {
    const calls: string[] = []
    await new Features({}).ProvisionObjects(
      webWith([followingContent], calls),
      [
        {
          id: 'b0b2a0a5-0000-0000-0000-000000000001',
          deactivate: false,
          force: false
        },
        { id: followingContent, deactivate: true, force: true }
      ]
    )

    assert.deepEqual(calls, [
      'add b0b2a0a5-0000-0000-0000-000000000001 false',
      `remove ${followingContent} true`
    ])
  })

  it('re-activates an active feature with force', async () => {
    const calls: string[] = []
    await new Features({}).ProvisionObjects(
      webWith([followingContent], calls),
      [{ id: followingContent, deactivate: false, force: true }]
    )

    assert.deepEqual(calls, [`add ${followingContent} true`])
  })
})

describe('Features: the same feature twice in a template', () => {
  /**
   * A fake web that keeps the features' state and answers like SharePoint: 500 to activating an
   * active feature, 400 to deactivating an inactive one.
   *
   * @param active - The active feature ids
   * @param calls - Where each call is recorded
   */
  function statefulWeb(active: Set<string>, calls: string[]): any {
    const collection: any = async () =>
      [...active].map((id) => ({ DefinitionId: id }))
    collection.select = () => collection
    collection.add = async (id: string, force: boolean) => {
      calls.push(`add ${id}`)
      if (active.has(id) && !force)
        throw Object.assign(new Error('already activated'), { status: 500 })
      active.add(id)
    }
    collection.remove = async (id: string) => {
      calls.push(`remove ${id}`)
      if (!active.has(id))
        throw Object.assign(new Error('not activated'), { status: 400 })
      active.delete(id)
    }
    return { features: collection }
  }

  it('follows each entry in order: deactivate then activate ends active', async () => {
    const active = new Set([followingContent])
    const calls: string[] = []
    await new Features({}).ProvisionObjects(statefulWeb(active, calls), [
      { id: followingContent, deactivate: true, force: false },
      { id: followingContent, deactivate: false, force: false }
    ])

    assert.deepEqual(calls, [
      `remove ${followingContent}`,
      `add ${followingContent}`
    ])
    assert.equal(active.has(followingContent), true)
  })

  it('activates a feature listed twice once', async () => {
    const active = new Set<string>()
    const calls: string[] = []
    await new Features({}).ProvisionObjects(statefulWeb(active, calls), [
      { id: followingContent, deactivate: false, force: false },
      { id: followingContent, deactivate: false, force: false }
    ])

    assert.deepEqual(calls, [`add ${followingContent}`])
  })
})

describe('Features: site collection scope', () => {
  const agentAssets = '9e14d30c-1e0d-4c8c-8dcb-a8d29f7d4c15'
  const line = (request: { method: string; path: string }) =>
    `${request.method} ${request.path}`

  /**
   * Runs `fn` and returns the messages it logged at Error.
   *
   * @param fn - The code under test
   */
  const errorsOf = async (fn: () => Promise<unknown>) => ({
    errors: (await captureLogs(fn)).entries
      .filter((entry) => entry.level === LogLevel.Error)
      .map((entry) => entry.message)
  })

  /**
   * A web, through real PnPjs, whose site collection and web have the given features active.
   *
   * @param site - The site collection's active feature ids
   * @param web - The web's active feature ids
   * @param refuse - A request path SharePoint refuses, if any
   */
  const wire = (site: string[], web: string[] = [], refuse?: string) =>
    createWireWeb((request) => {
      if (refuse && request.path.startsWith(refuse))
        throw Object.assign(new Error('Access denied.'), { status: 403 })
      if (request.method !== 'GET') return undefined
      if (request.path === '_api/site/features')
        return site.map((id) => ({ DefinitionId: id }))
      if (request.path === '_api/web/features')
        return web.map((id) => ({ DefinitionId: id }))
      return undefined
    })

  it('activates a site-scoped feature on the site collection, not on the web', async () => {
    const { web, requests } = wire([])
    await new Features({}).ProvisionObjects(web, [
      { id: agentAssets, deactivate: false, force: false, scope: 'site' }
    ])

    assert.deepEqual(requests.map(line), [
      'GET _api/site/features',
      'POST _api/site/features/add'
    ])
    assert.deepEqual(requests[1].body, {
      featdefScope: 0,
      featureId: agentAssets,
      force: false
    })
  })

  it('leaves an active site-scoped feature alone, and deactivates one', async () => {
    const { web, requests } = wire([agentAssets.toUpperCase()])
    await new Features({}).ProvisionObjects(web, [
      { id: agentAssets, deactivate: false, force: false, scope: 'site' },
      { id: agentAssets, deactivate: true, force: false, scope: 'site' }
    ])

    assert.deepEqual(requests.map(line), [
      'GET _api/site/features',
      'POST _api/site/features/remove'
    ])
  })

  it('keeps the scopes apart: the same id is read and written per scope', async () => {
    const { web, requests } = wire([], [followingContent])
    await new Features({}).ProvisionObjects(web, [
      { id: followingContent, deactivate: false, force: false },
      {
        id: followingContent,
        deactivate: false,
        force: false,
        scope: 'Site' as any
      }
    ])

    assert.deepEqual(requests.map(line), [
      'GET _api/web/features',
      'GET _api/site/features',
      'POST _api/site/features/add'
    ])
  })

  it('logs a refused feature as an error and goes on with the next', async () => {
    const { web, requests } = wire([], [], '_api/site/features/add')
    const logs = await errorsOf(() =>
      new Features({}).ProvisionObjects(web, [
        { id: agentAssets, deactivate: false, force: false, scope: 'site' },
        { id: followingContent, deactivate: false, force: false }
      ])
    )

    assert.deepEqual(requests.map(line), [
      'GET _api/site/features',
      'POST _api/site/features/add',
      'GET _api/web/features',
      'POST _api/web/features/add'
    ])
    assert.deepEqual(
      logs.errors.map((message) => message.replace(/^.*\): /, '')),
      [
        `Site collection feature ${agentAssets} could not be activated: Access denied.`
      ]
    )
  })

  it('leaves the site-scoped features out when the site collection cannot be read', async () => {
    const { web, requests } = wire([], [], '_api/site/features')
    const logs = await errorsOf(() =>
      new Features({}).ProvisionObjects(web, [
        { id: agentAssets, deactivate: false, force: false, scope: 'site' },
        { id: agentAssets, deactivate: true, force: false, scope: 'site' },
        { id: followingContent, deactivate: false, force: false }
      ])
    )

    assert.deepEqual(requests.map(line), [
      'GET _api/site/features',
      'GET _api/web/features',
      'POST _api/web/features/add'
    ])
    // One error for the scope, naming each feature of the template it leaves out, once.
    assert.equal(logs.errors.length, 1)
    assert.match(
      logs.errors[0],
      new RegExp(
        `site collection's features could not be read, so the template's site collection feature\\(s\\) ${agentAssets} are left as they are: Access denied\\.$`
      )
    )
    assert.doesNotMatch(logs.errors[0], new RegExp(followingContent))
  })

  it('logs a web feature SharePoint refuses and goes on', async () => {
    const { web, requests } = wire([], [], '_api/web/features/add')
    const logs = await errorsOf(() =>
      new Features({}).ProvisionObjects(web, [
        { id: agentAssets, deactivate: false, force: false },
        { id: followingContent, deactivate: true, force: false }
      ])
    )

    assert.deepEqual(requests.map(line), [
      'GET _api/web/features',
      'POST _api/web/features/add'
    ])
    assert.match(
      logs.errors[0],
      new RegExp(
        `Feature ${agentAssets} could not be activated: Access denied\\.$`
      )
    )
  })

  it('leaves out a feature with an unknown scope, as an error', async () => {
    const { web, requests } = wire([])
    const logs = await errorsOf(() =>
      new Features({}).ProvisionObjects(web, [
        {
          id: agentAssets,
          deactivate: false,
          force: false,
          scope: 'farm' as any
        }
      ])
    )

    assert.deepEqual(requests, [])
    assert.match(logs.errors[0], /scope 'farm'/)
  })
})
