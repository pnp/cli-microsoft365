import { z } from 'zod';
import auth from '../../../../Auth.js';
import { Logger } from '../../../../cli/Logger.js';
import { globalOptionsZod } from '../../../../Command.js';
import request, { CliRequestOptions } from '../../../../request.js';
import { formatting } from '../../../../utils/formatting.js';
import { powerPlatform } from '../../../../utils/powerPlatform.js';
import PowerPlatformCommand from '../../../base/PowerPlatformCommand.js';
import commands from '../../commands.js';

const permissions = ['edit', 'play'] as const;

export const options = z.strictObject({
  ...globalOptionsZod.shape,
  environmentName: z.string().min(1).alias('e').optional(),
  permission: z.enum(permissions).optional()
});

declare type Options = z.infer<typeof options>;

interface CommandArgs {
  options: Options;
}

interface ManagedAppResponse {
  value: any[];
  nextLink?: string;
}

class PpManagedAppListCommand extends PowerPlatformCommand {
  private static readonly maxPages = 200;

  public get name(): string {
    return commands.MANAGEDAPP_LIST;
  }

  public get description(): string {
    return 'Lists Copilot Managed Runtime apps (preview)';
  }

  public defaultProperties(): string[] | undefined {
    return ['id', 'name', 'displayName', 'lastDeployedTime'];
  }

  public get schema(): z.ZodTypeAny | undefined {
    return options;
  }

  public async commandAction(logger: Logger, args: CommandArgs): Promise<void> {
    try {
      let host: string;
      if (args.options.environmentName) {
        if (this.verbose) {
          await logger.logToStderr(`Retrieving managed apps in environment '${args.options.environmentName}'...`);
        }
        host = powerPlatform.getApiHost(args.options.environmentName, 'environment');
      }
      else {
        if (this.verbose) {
          await logger.logToStderr('Retrieving managed apps in the tenant...');
        }
        const tenantId = auth.connection.identityTenantId;
        if (!tenantId) {
          throw new Error('Could not determine the tenant id from the current connection. Log in again and retry.');
        }
        host = powerPlatform.getApiHost(tenantId, 'tenant');
      }

      // The API requires a permission filter. When none is specified, both
      // are queried and the results are merged (de-duplicated on id).
      const permissionsToQuery = args.options.permission ? [args.options.permission] : permissions;
      const items: any[] = [];
      const seenIds = new Set<string>();

      for (const permission of permissionsToQuery) {
        const apiPermission = permission === 'play' ? 'Repositories.MicrosoftApps.Play.Read' : 'Repositories.Repositories.Write';
        let url: string | undefined = `https://${host}/managedapps/apps?api-version=1&permission=${formatting.encodeQueryParameter(apiPermission)}`;
        let page = 0;

        while (url) {
          if (page === PpManagedAppListCommand.maxPages) {
            // A partial list must not look like a complete one.
            throw new Error(`Retrieving managed apps stopped after ${PpManagedAppListCommand.maxPages} pages while more results are available. The list is incomplete.`);
          }

          const requestOptions: CliRequestOptions = {
            url: url,
            headers: {
              accept: 'application/json'
            },
            responseType: 'json'
          };

          const res: ManagedAppResponse = await request.get<ManagedAppResponse>(requestOptions);
          for (const item of res.value) {
            if (item.id !== undefined) {
              if (seenIds.has(item.id)) {
                continue;
              }

              seenIds.add(item.id);
            }

            items.push(item);
          }

          url = res.nextLink ? this.resolveNextLink(res.nextLink, url, apiPermission) : undefined;
          page++;
        }
      }

      await logger.log(items);
    }
    catch (err: any) {
      this.handleRejectedODataJsonPromise(err);
    }
  }

  /**
   * The bearer token is sent along with every page request, so only follow
   * links that stay on a Power Platform API host. The API requires the
   * permission filter on every request, so it's added when the link omits it.
   */
  private resolveNextLink(nextLink: string, currentUrl: string, apiPermission: string): string {
    const next = new URL(nextLink, currentUrl);
    if (next.protocol !== 'https:' || !next.hostname.endsWith('.api.powerplatform.com')) {
      throw new Error(`Refusing to follow the next link to '${next.origin}'.`);
    }

    if (!next.searchParams.has('permission')) {
      next.search += `${next.search ? '&' : '?'}permission=${formatting.encodeQueryParameter(apiPermission)}`;
    }

    return next.toString();
  }
}

export default new PpManagedAppListCommand();
