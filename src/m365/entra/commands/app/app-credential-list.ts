import { Application, KeyCredential, PasswordCredential } from '@microsoft/microsoft-graph-types';
import { z } from 'zod';
import { globalOptionsZod } from '../../../../Command.js';
import { Logger } from '../../../../cli/Logger.js';
import GraphCommand from '../../../base/GraphCommand.js';
import { entraApp } from '../../../../utils/entraApp.js';
import commands from '../../commands.js';

export const options = z.strictObject({
  ...globalOptionsZod.shape,
  appId: z.guid().optional().alias('i'),
  appName: z.string().optional().alias('n'),
  appObjectId: z.guid().optional()
});

declare type Options = z.infer<typeof options>;

interface CommandArgs {
  options: Options;
}

interface AppCredential {
  keyId?: string;
  type: string;
  displayName?: string;
  startDateTime?: string;
  endDateTime?: string;
  hint?: string;
  thumbprint?: string;
}

class EntraAppCredentialListCommand extends GraphCommand {
  public get name(): string {
    return commands.APP_CREDENTIAL_LIST;
  }

  public get description(): string {
    return 'Lists the client secrets and certificates for a specified Entra application registration';
  }

  public get schema(): z.ZodType | undefined {
    return options;
  }

  public getRefinedSchema(schema: typeof options): z.ZodObject<any> | undefined {
    return schema
      .refine(options => [options.appId, options.appName, options.appObjectId].filter(o => o !== undefined).length === 1, {
        error: 'Specify either appId, appName, or appObjectId',
        params: {
          customCode: 'optionSet',
          options: ['appId', 'appName', 'appObjectId']
        }
      });
  }

  public defaultProperties(): string[] | undefined {
    return ['keyId', 'type', 'displayName', 'startDateTime', 'endDateTime'];
  }

  public async commandAction(logger: Logger, args: CommandArgs): Promise<void> {
    try {
      const application = await this.getApplication(args.options, logger);

      const credentials: AppCredential[] = [
        ...(application.passwordCredentials ?? []).map((secret: PasswordCredential): AppCredential => ({
          keyId: secret.keyId ?? undefined,
          type: 'Secret',
          displayName: secret.displayName ?? undefined,
          startDateTime: secret.startDateTime ?? undefined,
          endDateTime: secret.endDateTime ?? undefined,
          hint: secret.hint ?? undefined
        })),
        ...(application.keyCredentials ?? []).map((certificate: KeyCredential): AppCredential => ({
          keyId: certificate.keyId ?? undefined,
          type: 'Certificate',
          displayName: certificate.displayName ?? undefined,
          startDateTime: certificate.startDateTime ?? undefined,
          endDateTime: certificate.endDateTime ?? undefined,
          thumbprint: certificate.customKeyIdentifier ?? undefined
        }))
      ];

      await logger.log(credentials);
    }
    catch (err: any) {
      this.handleRejectedODataJsonPromise(err);
    }
  }

  private async getApplication(options: Options, logger: Logger): Promise<Application> {
    const properties = ['passwordCredentials', 'keyCredentials'];

    if (this.verbose) {
      await logger.logToStderr(`Retrieving credentials for Microsoft Entra application registration ${options.appObjectId ?? options.appId ?? options.appName}...`);
    }

    if (options.appObjectId) {
      return entraApp.getAppRegistrationByObjectId(options.appObjectId, properties);
    }

    if (options.appId) {
      return entraApp.getAppRegistrationByAppId(options.appId, properties);
    }

    return entraApp.getAppRegistrationByAppName(options.appName!, properties);
  }
}

export default new EntraAppCredentialListCommand();
