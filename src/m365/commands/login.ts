import fs from 'fs';
import { InteractionRequiredAuthError } from '@azure/msal-node';
import { z } from 'zod';
import auth, { AccessToken, AuthType, CloudType, Connection } from '../../Auth.js';
import Command, {
  CommandError, globalOptionsZod
} from '../../Command.js';
import { Logger } from '../../cli/Logger.js';
import { cli } from '../../cli/cli.js';
import { settingsNames } from '../../settingsNames.js';
import { zod } from '../../utils/zod.js';
import commands from './commands.js';

export const options = z.strictObject({
  ...globalOptionsZod.shape,
  authType: zod.coercedEnum(AuthType).optional().alias('t'),
  cloud: zod.coercedEnum(CloudType).optional(),
  userName: z.string().optional().alias('u'),
  password: z.string().optional().alias('p'),
  certificateFile: z.string().optional().alias('c')
    .refine(filePath => !filePath || fs.existsSync(filePath), {
      error: e => `Certificate file ${e.input} does not exist`
    }),
  certificateBase64Encoded: z.string().optional(),
  thumbprint: z.string().optional(),
  appId: z.string().optional(),
  tenant: z.string().optional(),
  secret: z.string().optional().alias('s'),
  connectionName: z.string().optional(),
  ensure: z.boolean().optional()
});
declare type Options = z.infer<typeof options>;

interface CommandArgs {
  options: Options;
}

class LoginCommand extends Command {
  public get name(): string {
    return commands.LOGIN;
  }

  public get description(): string {
    return 'Logs in to Microsoft 365';
  }

  public get schema(): z.ZodType | undefined {
    return options;
  }

  public getRefinedSchema(schema: typeof options): z.ZodObject<any> | undefined {
    return schema
      .refine(options => typeof options.appId !== 'undefined' ||
        cli.getClientId() ||
        options.authType === 'identity' ||
        options.authType === 'federatedIdentity' ||
        // when ensuring a stored connection, its appId is used
        (options.ensure && options.connectionName && auth.getAllConnections().then(connections => connections.some(c => c.name === options.connectionName))), {
        error: `appId is required. TIP: use the "m365 setup" command to configure the default appId.`,
        path: ['appId'],
        params: {
          customCode: 'required'
        }
      })
      .refine(options => options.authType !== 'password' || options.userName ||
        this.hasStoredConnectionCredential(options, AuthType.Password, connection => !!connection.userName), {
        error: 'Username is required when using password authentication.',
        path: ['userName'],
        params: {
          customCode: 'required'
        }
      })
      .refine(options => options.authType !== 'password' || options.password ||
        this.hasStoredConnectionCredential(options, AuthType.Password, connection => !!connection.password), {
        error: 'Password is required when using password authentication.',
        path: ['password'],
        params: {
          customCode: 'required'
        }
      })
      .refine(options => options.authType !== 'certificate' || !(options.certificateFile && options.certificateBase64Encoded), {
        error: 'Specify either certificateFile or certificateBase64Encoded, but not both.',
        path: ['certificateBase64Encoded'],
        params: {
          customCode: 'optionSet',
          options: ['certificateFile', 'certificateBase64Encoded']
        }
      })
      .refine(options => options.authType !== 'certificate' ||
        options.certificateFile ||
        options.certificateBase64Encoded ||
        cli.getConfig().get(settingsNames.clientCertificateFile) ||
        cli.getConfig().get(settingsNames.clientCertificateBase64Encoded) ||
        this.hasStoredConnectionCredential(options, AuthType.Certificate, connection => !!connection.certificate), {
        error: 'Specify either certificateFile or certificateBase64Encoded.',
        path: ['certificateFile'],
        params: {
          customCode: 'optionSet',
          options: ['certificateFile', 'certificateBase64Encoded']
        }
      })
      .refine(options => options.authType !== 'secret' ||
        options.secret ||
        cli.getConfig().get(settingsNames.clientSecret) ||
        this.hasStoredConnectionCredential(options, AuthType.Secret, connection => !!connection.secret), {
        error: 'Secret is required when using secret authentication.',
        path: ['secret'],
        params: {
          customCode: 'required'
        }
      })
      .refine(options => options.ensure ||
        !options.connectionName ||
        auth.getAllConnections().then(connections => !connections.some(c => c.name === options.connectionName)), {
        error: e => `Connection with name '${(e.input as Options).connectionName}' already exists.`,
        path: ['connectionName']
      });
  }

  public async commandAction(logger: Logger, args: CommandArgs): Promise<void> {
    if (this.debug) {
      await logger.logToStderr(`Logging out from Microsoft 365...`);
    }

    if (args.options.ensure && args.options.connectionName) {
      const connection = await this.getStoredConnection(args.options.connectionName);
      if (connection) {
        await this.ensureStoredConnection(logger, args.options, connection);
      }
      else {
        auth.connection.deactivate();
        await this.login(logger, args.options);
      }

      return;
    }

    if (this.shouldLogin(args.options)) {
      auth.connection.deactivate();
      await this.login(logger, args.options);
    }
    else {
      await this.ensureAccessToken(logger);
    }
  }

  public async action(logger: Logger, args: CommandArgs): Promise<void> {
    try {
      await auth.restoreAuth();
    }
    catch (error: any) {
      throw new CommandError(error);
    }

    await this.initAction(args, logger);
    await this.commandAction(logger, args);
  }

  private async getStoredConnection(connectionName: string): Promise<Connection | undefined> {
    if (auth.connection.active && auth.connection.name === connectionName) {
      return auth.connection;
    }

    return (await auth.getAllConnections()).find(c => c.name === connectionName);
  }

  private async hasStoredConnectionCredential(options: Options, authType: AuthType, predicate: (connection: Connection) => boolean): Promise<boolean> {
    if (!options.ensure || !options.connectionName) {
      return false;
    }

    const connection = await this.getStoredConnection(options.connectionName);
    return connection?.authType === authType && predicate(connection);
  }

  private async ensureStoredConnection(logger: Logger, options: Options, connection: Connection): Promise<void> {
    // options that weren't specified are taken from the stored connection
    // rather than from the CLI configuration, so that the connection is
    // ensured using its own app, tenant and authentication method
    const connectionOptions = this.getOptionsFromConnection(options, connection);

    if (this.hasDifferentSettings(options, connection, connectionOptions.authType!, connectionOptions.cloud!)) {
      await this.removeStoredConnection(connection.name!);
      auth.connection.deactivate();
      await this.login(logger, connectionOptions);
      return;
    }

    if (connection !== auth.connection) {
      await auth.switchToConnection(connection);
    }

    // refreshes the access token if it expired, silently if possible
    try {
      await this.ensureAccessToken(logger, true);
    }
    catch (error: unknown) {
      if (!(error instanceof InteractionRequiredAuthError) ||
        (connectionOptions.authType !== AuthType.Browser &&
          connectionOptions.authType !== AuthType.DeviceCode &&
          connectionOptions.authType !== AuthType.Password)) {
        throw error;
      }

      await this.removeStoredConnection(connection.name!);
      auth.connection.deactivate();
      await this.login(logger, connectionOptions);
    }
  }

  private getOptionsFromConnection(options: Options, connection: Connection): Options {
    const authType = options.authType ?? connection.authType;
    const sameAuthType = authType === connection.authType;
    const certificateSpecified = options.certificateFile !== undefined || options.certificateBase64Encoded !== undefined;

    return {
      ...options,
      authType: authType,
      cloud: options.cloud ?? connection.cloudType,
      appId: options.appId ?? connection.appId,
      tenant: options.tenant ?? connection.tenant,
      userName: options.userName ?? (sameAuthType ? connection.userName : undefined),
      password: options.password ?? (sameAuthType ? connection.password : undefined),
      secret: options.secret ?? (sameAuthType ? connection.secret : undefined),
      certificateBase64Encoded: certificateSpecified ? options.certificateBase64Encoded : (sameAuthType ? connection.certificate : undefined),
      thumbprint: options.thumbprint ?? (!certificateSpecified && sameAuthType ? connection.thumbprint : undefined)
    };
  }

  private async removeStoredConnection(connectionName: string): Promise<void> {
    // getAllConnections returns the cached list that's persisted after
    // a successful login, so removing the connection here ensures that
    // the new connection replaces it rather than duplicating its name
    const allConnections = await auth.getAllConnections();
    const index = allConnections.findIndex(c => c.name === connectionName);
    if (index > -1) {
      allConnections.splice(index, 1);
    }
  }

  private shouldLogin(options: Options): boolean {
    if (!auth.connection.active) {
      return true;
    }

    if (!options.ensure) {
      return true;
    }

    const authType = options.authType || cli.getSettingWithDefaultValue<string>(settingsNames.authType, 'deviceCode') as AuthType;
    if (this.hasDifferentSettings(options, auth.connection, authType, options.cloud ?? CloudType.Public)) {
      return true;
    }

    const now: Date = new Date();
    const accessToken: AccessToken | undefined = auth.connection.accessTokens[auth.defaultResource];

    const expiresOn: Date = accessToken && accessToken.expiresOn ?
      // if expiresOn is serialized from the service file, it's set as a string
      // if it's coming from MSAL, it's a Date
      typeof accessToken.expiresOn === 'string' ? new Date(accessToken.expiresOn) : accessToken.expiresOn
      : new Date(0);

    return expiresOn < now;
  }

  private hasDifferentSettings(options: Options, connection: Connection, authType: AuthType, cloud: CloudType): boolean {
    if (authType !== connection.authType) {
      return true;
    }

    if (cloud !== connection.cloudType) {
      return true;
    }

    if (options.appId && options.appId !== connection.appId) {
      return true;
    }

    if (options.tenant && options.tenant !== connection.tenant) {
      return true;
    }

    const passwordChanged = options.password !== undefined && options.password !== connection.password;
    if (authType === AuthType.Password &&
      (passwordChanged || (options.userName !== undefined && options.userName !== connection.userName))) {
      return true;
    }

    if (authType === AuthType.Certificate) {
      const certificate = options.certificateFile ?
        fs.readFileSync(options.certificateFile, 'base64') :
        options.certificateBase64Encoded;
      if (passwordChanged ||
        (options.thumbprint !== undefined && options.thumbprint !== connection.thumbprint) ||
        (certificate !== undefined && certificate !== connection.certificate)) {
        return true;
      }
    }

    if (authType === AuthType.Identity && (options.userName && options.userName !== connection.userName)) {
      return true;
    }

    if (authType === AuthType.Secret && (options.secret && options.secret !== connection.secret)) {
      return true;
    }

    return false;
  }

  private async ensureAccessToken(logger: Logger, preserveError: boolean = false): Promise<void> {
    try {
      await auth.ensureAccessToken(auth.defaultResource, logger, this.debug);
      auth.connection.active = true;
    }
    catch (error: any) {
      if (this.debug) {
        await logger.logToStderr('Error:');
        await logger.logToStderr(error);
        await logger.logToStderr('');
      }

      if (preserveError) {
        throw error;
      }

      throw new CommandError(error.message);
    }
  }

  private getCertificate(options: Options): string | undefined {
    // command args take precedence over settings
    if (options.certificateFile) {
      return fs.readFileSync(options.certificateFile).toString('base64');
    }
    if (options.certificateBase64Encoded) {
      return options.certificateBase64Encoded;
    }
    return cli.getConfig().get(settingsNames.clientCertificateFile) ||
      cli.getConfig().get(settingsNames.clientCertificateBase64Encoded);
  };

  private async login(logger: Logger, options: Options): Promise<void> {
    if (this.verbose) {
      await logger.logToStderr(`Signing in to Microsoft 365...`);
    }

    const authType = options.authType || cli.getSettingWithDefaultValue<string>(settingsNames.authType, 'deviceCode');
    auth.connection.appId = options.appId || cli.getClientId();
    auth.connection.tenant = options.tenant || cli.getTenant();
    auth.connection.name = options.connectionName;

    switch (authType) {
      case 'password':
        auth.connection.authType = AuthType.Password;
        auth.connection.userName = options.userName;
        auth.connection.password = options.password;
        break;
      case 'certificate':
        auth.connection.authType = AuthType.Certificate;
        auth.connection.certificate = this.getCertificate(options);
        auth.connection.thumbprint = options.thumbprint;
        auth.connection.password = options.password ?? cli.getConfig().get(settingsNames.clientCertificatePassword);
        break;
      case 'identity':
        auth.connection.authType = AuthType.Identity;
        auth.connection.userName = options.userName;
        break;
      case 'federatedIdentity':
        auth.connection.authType = AuthType.FederatedIdentity;
        break;
      case 'browser':
        auth.connection.authType = AuthType.Browser;
        break;
      case 'secret':
        auth.connection.authType = AuthType.Secret;
        auth.connection.secret = options.secret || cli.getConfig().get(settingsNames.clientSecret);
        break;
    }

    auth.connection.cloudType = options.cloud ?? CloudType.Public;
    await this.ensureAccessToken(logger);

    const details = auth.getConnectionDetails(auth.connection);

    if (this.debug) {
      (details as any).accessToken = JSON.stringify(auth.connection.accessTokens, null, 2);
    }

    await logger.log(details);
  };
}

export default new LoginCommand();