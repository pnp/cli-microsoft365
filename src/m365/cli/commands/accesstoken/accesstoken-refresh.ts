import { z } from 'zod';
import auth, { Auth } from '../../../../Auth.js';
import { Logger } from '../../../../cli/Logger.js';
import Command, { globalOptionsZod } from '../../../../Command.js';
import commands from '../../commands.js';

export const options = z.strictObject({
  ...globalOptionsZod.shape,
  resource: z.string().optional().alias('r')
});

declare type Options = z.infer<typeof options>;

interface CommandArgs {
  options: Options;
}

class CliAccessTokenRefreshCommand extends Command {
  public get name(): string {
    return commands.ACCESSTOKEN_REFRESH;
  }

  public get description(): string {
    return 'Refreshes all cached access tokens';
  }

  public get schema(): z.ZodType {
    return options;
  }

  public async commandAction(logger: Logger, args: CommandArgs): Promise<void> {
    try {
      const resources = this.getResourcesToRefresh(args.options.resource);

      if (resources.length === 0) {
        if (this.verbose) {
          await logger.logToStderr('No cached access tokens found.');
        }
        return;
      }

      for (const resource of resources) {
        if (this.verbose) {
          await logger.logToStderr(`Refreshing access token for '${resource}'...`);
        }

        await auth.ensureAccessToken(resource, logger, this.debug, true);
      }
    }
    catch (err: any) {
      this.handleRejectedODataJsonPromise(err);
    }
  }

  private getResourcesToRefresh(resourceOption?: string): string[] {
    if (!resourceOption) {
      return Object.keys(auth.connection.accessTokens);
    }

    let resource = resourceOption;

    if (resource.toLowerCase() === 'sharepoint') {
      if (auth.connection.spoUrl) {
        resource = auth.connection.spoUrl;
      }
      else {
        throw `SharePoint URL undefined. Use the 'm365 spo set --url https://contoso.sharepoint.com' command to set the URL`;
      }
    }
    else if (resource.toLowerCase() === 'graph') {
      resource = Auth.getEndpointForResource('https://graph.microsoft.com', auth.connection.cloudType);
    }

    return [resource];
  }
}

export default new CliAccessTokenRefreshCommand();
