import { Logger, LogLevel } from '@pnp/logging'
import { DefaultHandlerSort } from '../../src/handlers/exports'
import { WebProvisioner } from '../../src/webprovisioner'
import { handlerOrder, planHandlers, withoutSiteFeatures } from './cli'
import { ISiteConnection } from './connect'
import { ILogRecord, startRun } from './logs'

/**
 * What one template run did: the handlers it ran (from the progress callback), the ones it left
 * out because they are applied only when asked (Taxonomy), the errors and warnings the handlers
 * logged, and the
 * `ProvisioningError` it stopped with, if any. `apply` never throws for a failed run, so callers
 * (the runner, the tests) can assert on it.
 */
export interface IApplyResult {
  order: string[]
  skipped: string[]
  /** The ids of the site-collection-scoped features left out (applied only with `siteFeatures`). */
  skippedSiteFeatures: string[]
  /** Every line the run logged, at Info and above. */
  entries: ILogRecord[]
  errors: ILogRecord[]
  warnings: ILogRecord[]
  error?: any
}

export interface IApplyOptions {
  /** Only these handlers (validated against the engine; Taxonomy too, when named). */
  handlers?: string[]
  /** Values for `{parameter:...}` tokens. */
  parameters?: Record<string, string>
  /**
   * Also apply the `scope: 'site'` features. They change the web's site collection, which removing
   * a scratch web does not undo, so they are left out unless asked for.
   */
  siteFeatures?: boolean
  /** Print the engine's log lines with this prefix; without it the run is quiet. */
  prefix?: string
  /** Called as each handler starts. */
  onHandler?: (handler: string) => void
}

/**
 * Applies a template to a site the way PP365's PackageInstaller does
 * (`WebProvisioner(web).setup({ spfxContext, ... }).applyTemplate(schema)`), with the SPFx
 * context stand-in of the connection.
 *
 * @param conn - The site
 * @param schema - The template
 * @param options - Handlers, parameters, logging
 */
export async function apply(
  conn: ISiteConnection,
  schema: Record<string, any>,
  options: IApplyOptions = {}
): Promise<IApplyResult> {
  const skippedSiteFeatures = options.siteFeatures
    ? []
    : withoutSiteFeatures(schema).left
  if (skippedSiteFeatures.length) schema = withoutSiteFeatures(schema).schema
  const plan = planHandlers(
    schema,
    handlerOrder(DefaultHandlerSort),
    options.handlers
  )
  const logs = startRun()
  // Collect Info and above; without a prefix there is no console listener, so the run is quiet.
  if (!options.prefix) Logger.activeLogLevel = LogLevel.Info
  const provisioner = new WebProvisioner(conn.web).setup({
    spfxContext: conn.context,
    parameters: options.parameters ?? {},
    // Without `logging` the engine subscribes no console listener: a quiet run.
    ...(options.prefix
      ? { logging: { prefix: options.prefix, activeLogLevel: LogLevel.Info } }
      : {})
  })
  const order: string[] = []
  let error: any
  try {
    await provisioner.applyTemplate(schema, plan.run, (handler) => {
      order.push(handler)
      if (options.onHandler) options.onHandler(handler)
    })
  } catch (caught) {
    error = caught
  }
  return {
    order,
    skipped: plan.skipped,
    skippedSiteFeatures,
    entries: logs.entries.slice(),
    errors: logs.errors(),
    warnings: logs.warnings(),
    error
  }
}
