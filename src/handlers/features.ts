import { extractWebUrl, IWeb, Site } from '@pnp/sp/presets/all'
import { IProvisioningConfig } from '../provisioningconfig'
import { ProvisioningContext } from '../provisioningcontext'
import { readableErrorMessage } from '../provisioningerror'
import { IFeature } from '../schema'
import { HandlerBase } from './handlerbase'

/** Where a feature is activated: on the web, or on its site collection. */
type FeatureScope = 'web' | 'site'

/** The feature collection of a scope, as the handler uses it. */
interface IFeatureCollection {
  select(...selects: string[]): any
  add(id: string, force?: boolean): Promise<any>
  remove(id: string, force?: boolean): Promise<any>
}

/** A scope's features, and the ids that are active there (`undefined`: they could not be read). */
interface IScopeState {
  features: IFeatureCollection
  active?: Set<string>
}

/**
 * Describes the Features Object Handler
 */
export class Features extends HandlerBase {
  /**
   * Creates a new instance of the ObjectFeatures class
   *
   * @param config - Provisioning config
   */
  constructor(config: IProvisioningConfig) {
    super('Features', config)
  }

  /**
   * Provisioning features, on the web or, with `scope: 'site'`, on its site collection. A feature
   * already in the requested state is left as it is (logged): SharePoint refuses to activate an
   * active feature (500) or deactivate an inactive one (400), so re-applying a template used to
   * stop it here. `force` re-activates an active feature. A feature SharePoint refuses (a
   * site-scoped one without `scope: 'site'`, one the account may not activate, one the tenant does
   * not have) is logged as an error, naming it, and the next one is tried.
   *
   * @param web - The web
   * @param features - The features to provision
   * @param context - Provisioning context
   */
  public async ProvisionObjects(
    web: IWeb,
    features: IFeature[],
    context?: ProvisioningContext
  ): Promise<void> {
    super.scope_started()
    try {
      const scopes: { [scope: string]: IScopeState } = {}
      for (const feature of features) {
        const scope = Features.scopeOf(feature)
        if (!scope) {
          super.log_error(
            'ProvisionObjects',
            `Feature ${feature.id} has the scope '${feature.scope}', which is not 'web' or 'site', and is left out.`
          )
          continue
        }
        if (!scopes[scope])
          scopes[scope] = await this.loadScope(
            web,
            scope,
            features
              .filter((other) => Features.scopeOf(other) === scope)
              .map((other) => other.id),
            context
          )
        const { active } = scopes[scope]
        // The site collection's features could not be read: said once, in `loadScope`.
        if (!active) continue
        await this.processFeature(
          feature,
          scope,
          scopes[scope].features,
          active
        )
      }
      super.scope_ended()
    } catch (error) {
      super.scope_ended(error)
      throw error
    }
  }

  /**
   * Activates or deactivates a feature, unless it is in that state; a refusal is logged, naming
   * the feature, and not thrown.
   *
   * @param feature - The feature
   * @param scope - Its scope
   * @param features - The scope's features
   * @param active - The ids active in the scope, kept up to date
   */
  private async processFeature(
    feature: IFeature,
    scope: FeatureScope,
    features: IFeatureCollection,
    active: Set<string>
  ): Promise<void> {
    const label =
      scope === 'site'
        ? `Site collection feature ${feature.id}`
        : `Feature ${feature.id}`
    const id = Features.normalise(feature.id)
    const isActive = active.has(id)
    if (feature.deactivate && !isActive) {
      super.log_info(
        'ProvisionObjects',
        `${label} is not active, nothing to deactivate.`
      )
      return
    }
    if (!feature.deactivate && isActive && !feature.force) {
      super.log_info('ProvisionObjects', `${label} is already active.`)
      return
    }
    try {
      if (feature.deactivate) {
        await features.remove(feature.id, feature.force)
        active.delete(id)
      } else {
        await features.add(feature.id, feature.force)
        active.add(id)
      }
    } catch (error) {
      super.log_error(
        'ProvisionObjects',
        `${label} could not be ${
          feature.deactivate ? 'deactivated' : 'activated'
        }: ${readableErrorMessage(error) ?? 'unknown error'}`
      )
    }
  }

  /**
   * The features of a scope and the ids active there, read once per scope. The web's are read as
   * before: a failure is thrown. The site collection's are only read for a template that has a
   * site-scoped feature; a failure is logged as one error, naming the template's features that are
   * left out because of it.
   *
   * @param web - The web
   * @param scope - The scope
   * @param ids - The ids of the template's features in the scope
   * @param context - Provisioning context
   */
  private async loadScope(
    web: IWeb,
    scope: FeatureScope,
    ids: string[],
    context?: ProvisioningContext
  ): Promise<IScopeState> {
    if (scope === 'web')
      return {
        features: web.features,
        active: await Features.readActive(web.features)
      }
    try {
      const webUrl = (context && context.webUrl) || extractWebUrl(web.toUrl())
      const features = Site([web, webUrl]).features
      return { features, active: await Features.readActive(features) }
    } catch (error) {
      super.log_error(
        'ProvisionObjects',
        `The site collection's features could not be read, so the template's site collection feature(s) ${ids
          .filter((id, index) => ids.indexOf(id) === index)
          .join(', ')} are left as they are: ${
          readableErrorMessage(error) ?? 'unknown error'
        }`
      )
      return { features: undefined }
    }
  }

  /**
   * The ids of a scope's active features, normalised.
   *
   * @param features - The scope's features
   */
  private static async readActive(
    features: IFeatureCollection
  ): Promise<Set<string>> {
    const active: Array<{ DefinitionId: string }> = await features.select(
      'DefinitionId'
    )()
    return new Set(
      active.map((feature) => Features.normalise(feature.DefinitionId))
    )
  }

  /**
   * A feature's scope: `web` unless the template says `site` (in any letter case); `undefined`
   * for anything else.
   *
   * @param feature - The feature
   */
  private static scopeOf(feature: IFeature): FeatureScope | undefined {
    if (feature.scope === undefined || feature.scope === null) return 'web'
    const scope = String(feature.scope).toLowerCase()
    return scope === 'web' || scope === 'site' ? scope : undefined
  }

  /**
   * A feature id for comparison: lower case, without braces.
   *
   * @param id - The id
   */
  private static normalise(id: string): string {
    return String(id).toLowerCase().replace(/[{}]/g, '')
  }
}
