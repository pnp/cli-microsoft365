import assert from 'assert';
import { InteractionRequiredAuthError } from '@azure/msal-node';
import Configstore from 'configstore';
import fs from 'fs';
import sinon from 'sinon';
import auth, { AuthType, CertificateType, CloudType, Connection } from '../../Auth.js';
import { CommandArgs, CommandError } from '../../Command.js';
import { CommandInfo } from '../../cli/CommandInfo.js';
import { Logger } from '../../cli/Logger.js';
import { cli } from '../../cli/cli.js';
import { settingsNames } from '../../settingsNames.js';
import { telemetry } from '../../telemetry.js';
import { pid } from '../../utils/pid.js';
import { session } from '../../utils/session.js';
import { sinonUtil } from '../../utils/sinonUtil.js';
import commands from './commands.js';
import command, { options } from './login.js';

describe(commands.LOGIN, () => {
  let log: string[];
  let logger: Logger;
  let commandInfo: CommandInfo;
  let commandOptionsSchema: typeof options;
  let config: Configstore;
  let deactivateStub: sinon.SinonStub;

  before(() => {
    sinon.stub(auth, 'restoreAuth').callsFake(() => Promise.resolve());
    sinon.stub(auth, 'clearConnectionInfo').callsFake(() => Promise.resolve());
    sinon.stub(auth, 'storeConnectionInfo').callsFake(() => Promise.resolve());
    sinon.stub(telemetry, 'trackEvent').resolves();
    sinon.stub(pid, 'getProcessName').callsFake(() => '');
    sinon.stub(session, 'getId').callsFake(() => '');
    commandInfo = cli.getCommandInfo(command);
    commandOptionsSchema = commandInfo.command.getSchemaToParse() as typeof options;
    auth.connection.accessTokens[auth.defaultResource] = {
      expiresOn: '123',
      accessToken: 'abc'
    };
    config = cli.getConfig();
  });

  beforeEach(() => {
    log = [];
    logger = {
      log: async (msg: string) => {
        log.push(msg);
      },
      logRaw: async (msg: string) => {
        log.push(msg);
      },
      logToStderr: async (msg: string) => {
        log.push(msg);
      }
    };
    deactivateStub = sinon.stub(auth.connection, 'deactivate').callsFake(() => { });
    sinon.stub(auth, 'ensureAccessToken').callsFake(async () => {
      auth.connection.name = '028de82d-7fd9-476e-a9fd-be9714280ff3';
      auth.connection.identityName = 'alexw@contoso.com';
      auth.connection.identityId = '028de82d-7fd9-476e-a9fd-be9714280ff3';
      auth.connection.identityTenantId = 'db308122-52f3-4241-af92-1734aa6e2e50';
      return '';
    });
    sinon.stub(config, 'get').returns(undefined);
  });

  afterEach(() => {
    sinonUtil.restore([
      fs.existsSync,
      fs.readFileSync,
      auth.connection.deactivate,
      auth.ensureAccessToken,
      config.get
    ]);
  });

  after(() => {
    sinon.restore();
  });

  it('has correct name', () => {
    assert.strictEqual(command.name.startsWith(commands.LOGIN), true);
  });

  it('has a description', () => {
    assert.notStrictEqual(command.description, null);
  });

  it('in telemetry tracks the specified cloud', () => {
    const args: CommandArgs = { options: { cloud: 'USGov' } };
    const telemetryProperties = (command as any).getTelemetryProperties(args);
    assert.strictEqual(telemetryProperties.cloud, 'USGov');
  });

  it('logs in to Microsoft 365', async () => {
    await command.action(logger, {
      options: commandOptionsSchema.parse({
        appId: '00000000-0000-0000-0000-000000000000',
        tenant: '00000000-0000-0000-0000-000000000000'
      })
    });
    assert(auth.connection.active);
  });

  it('logs in to Microsoft 365 using appId and tenant set in CLI config', async () => {
    sinonUtil.restore(config.get);
    sinon.stub(config, 'get').callsFake(setting => {
      if (setting === settingsNames.clientId) {
        return '00000000-0000-0000-0000-000000000000';
      }
      else if (setting === settingsNames.tenantId) {
        return '00000000-0000-0000-0000-000000000000';
      }
      else {
        return undefined;
      }
    });
    await command.action(logger, {
      options: commandOptionsSchema.parse({})
    });
    assert(auth.connection.active);
  });

  it('logs in to Microsoft 365 (debug)', async () => {
    await command.action(logger, {
      options: commandOptionsSchema.parse({
        appId: '00000000-0000-0000-0000-000000000000',
        tenant: '00000000-0000-0000-0000-000000000000',
        debug: true
      })
    });
    assert(auth.connection.active);
  });

  it('logs in to Microsoft 365 using username and password when authType password set', async () => {
    await command.action(logger, {
      options: commandOptionsSchema.parse({
        appId: '00000000-0000-0000-0000-000000000000',
        tenant: '00000000-0000-0000-0000-000000000000',
        authType: 'password',
        userName: 'user',
        password: 'password'
      })
    });
    assert.strictEqual(auth.connection.authType, AuthType.Password, 'Incorrect authType set');
    assert.strictEqual(auth.connection.userName, 'user', 'Incorrect user name set');
    assert.strictEqual(auth.connection.password, 'password', 'Incorrect password set');
  });

  it('logs in to Microsoft 365 using certificate when authType certificate set and certificateFile is provided', async () => {
    sinon.stub(fs, 'readFileSync').callsFake(() => 'certificate');
    sinon.stub(fs, 'existsSync').callsFake(() => true);

    await command.action(logger, {
      options: commandOptionsSchema.parse({
        appId: '00000000-0000-0000-0000-000000000000',
        tenant: '00000000-0000-0000-0000-000000000000',
        authType: 'certificate',
        certificateFile: 'certificate'
      })
    });
    assert.strictEqual(auth.connection.authType, AuthType.Certificate, 'Incorrect authType set');
    assert.strictEqual(auth.connection.certificate, 'certificate', 'Incorrect certificate set');
  });

  it('logs in to Microsoft 365 using certificate when authType certificate set and certificate password is provided', async () => {
    sinon.stub(fs, 'readFileSync').callsFake(() => 'certificate');
    sinon.stub(fs, 'existsSync').callsFake(() => true);

    await command.action(logger, {
      options: commandOptionsSchema.parse({
        appId: '00000000-0000-0000-0000-000000000000',
        tenant: '00000000-0000-0000-0000-000000000000',
        authType: 'certificate',
        certificateFile: 'certificate',
        password: 'p@$$w0rd'
      })
    });
    assert.strictEqual(auth.connection.authType, AuthType.Certificate, 'Incorrect authType set');
    assert.strictEqual(auth.connection.certificate, 'certificate', 'Incorrect certificate set');
    assert.strictEqual(auth.connection.password, 'p@$$w0rd', 'Incorrect password set');
  });

  it('logs in to Microsoft 365 using certificate when authType certificate set and certificate password is empty', async () => {
    sinon.stub(fs, 'readFileSync').callsFake(() => 'certificate');
    sinon.stub(fs, 'existsSync').callsFake(() => true);

    await command.action(logger, {
      options: commandOptionsSchema.parse({
        appId: '00000000-0000-0000-0000-000000000000',
        tenant: '00000000-0000-0000-0000-000000000000',
        authType: 'certificate',
        certificateFile: 'certificate',
        password: ''
      })
    });
    assert.strictEqual(auth.connection.authType, AuthType.Certificate, 'Incorrect authType set');
    assert.strictEqual(auth.connection.certificate, 'certificate', 'Incorrect certificate set');
    assert.strictEqual(auth.connection.password, '', 'Incorrect password set');
  });

  it('logs in to Microsoft 365 using certificate when authType certificate set with thumbprint', async () => {
    sinon.stub(fs, 'readFileSync').callsFake(() => 'certificate');
    sinon.stub(fs, 'existsSync').callsFake(() => true);

    await command.action(logger, {
      options: commandOptionsSchema.parse({
        appId: '00000000-0000-0000-0000-000000000000',
        tenant: '00000000-0000-0000-0000-000000000000',
        authType: 'certificate',
        certificateFile: 'certificate',
        thumbprint: 'thumbprint'
      })
    });
    assert.strictEqual(auth.connection.authType, AuthType.Certificate, 'Incorrect authType set');
    assert.strictEqual(auth.connection.certificate, 'certificate', 'Incorrect certificate set');
    assert.strictEqual(auth.connection.thumbprint, 'thumbprint', 'Incorrect thumbprint set');
  });

  it('logs in to Microsoft 365 using certificate when authType certificate set and certificateBase64Encoded is provided', async () => {
    await command.action(logger, {
      options: commandOptionsSchema.parse({
        appId: '00000000-0000-0000-0000-000000000000',
        tenant: '00000000-0000-0000-0000-000000000000',
        authType: 'certificate',
        certificateBase64Encoded: 'certificate',
        thumbprint: 'thumbprint'
      })
    });
    assert.strictEqual(auth.connection.authType, AuthType.Certificate, 'Incorrect authType set');
    assert.strictEqual(auth.connection.certificate, 'certificate', 'Incorrect certificate set');
    assert.strictEqual(auth.connection.thumbprint, 'thumbprint', 'Incorrect thumbprint set');
  });

  it('logs in to Microsoft 365 using certificate when authType certificate set and certificateBase64Encoded is set in CLI config', async () => {
    sinonUtil.restore(config.get);
    sinon.stub(config, 'get').callsFake(setting => {
      if (setting === settingsNames.clientCertificateBase64Encoded) {
        return 'certificate';
      }
      else {
        return undefined;
      }
    });
    await command.action(logger, {
      options: commandOptionsSchema.parse({
        appId: '00000000-0000-0000-0000-000000000000',
        tenant: '00000000-0000-0000-0000-000000000000',
        authType: 'certificate',
        thumbprint: 'thumbprint'
      })
    });
    assert.strictEqual(auth.connection.authType, AuthType.Certificate, 'Incorrect authType set');
    assert.strictEqual(auth.connection.certificate, 'certificate', 'Incorrect certificate set');
    assert.strictEqual(auth.connection.thumbprint, 'thumbprint', 'Incorrect thumbprint set');
  });

  it('logs in to Microsoft 365 using certificate when authType certificate set and clientCertificatePassword is set in CLI config', async () => {
    sinonUtil.restore(config.get);
    sinon.stub(config, 'get').callsFake(setting => {
      if (setting === settingsNames.clientCertificateBase64Encoded) {
        return 'certificate';
      }
      if (setting === settingsNames.clientCertificatePassword) {
        return 'p@$$w0rd';
      }
      return undefined;
    });
    await command.action(logger, {
      options: commandOptionsSchema.parse({
        appId: '00000000-0000-0000-0000-000000000000',
        tenant: '00000000-0000-0000-0000-000000000000',
        authType: 'certificate'
      })
    });
    assert.strictEqual(auth.connection.authType, AuthType.Certificate, 'Incorrect authType set');
    assert.strictEqual(auth.connection.certificate, 'certificate', 'Incorrect certificate set');
    assert.strictEqual(auth.connection.password, 'p@$$w0rd', 'Incorrect password set');
  });

  it('logs in to Microsoft 365 using certificate when authType certificate set and certificateFile is set in CLI config', async () => {
    sinonUtil.restore(config.get);
    sinon.stub(config, 'get').callsFake(setting => {
      if (setting === settingsNames.clientCertificateFile) {
        return 'certificate.pfx';
      }
      else {
        return undefined;
      }
    });
    sinon.stub(fs, 'readFileSync').withArgs('certificate.pfx').returns(Buffer.from('certificate'));

    await command.action(logger, {
      options: commandOptionsSchema.parse({
        appId: '00000000-0000-0000-0000-000000000000',
        tenant: '00000000-0000-0000-0000-000000000000',
        authType: 'certificate',
        thumbprint: 'thumbprint'
      })
    });
    assert.strictEqual(auth.connection.authType, AuthType.Certificate, 'Incorrect authType set');
    assert.strictEqual(auth.connection.certificate, Buffer.from('certificate').toString('base64'), 'Incorrect certificate set');
    assert.strictEqual(auth.connection.thumbprint, 'thumbprint', 'Incorrect thumbprint set');
  });

  it('logs in to Microsoft 365 using system managed identity when authType identity set', async () => {
    await command.action(logger, {
      options: commandOptionsSchema.parse({
        appId: '00000000-0000-0000-0000-000000000000',
        tenant: '00000000-0000-0000-0000-000000000000',
        authType: 'identity',
        userName: 'ac9fbed5-804c-4362-a369-21a4ec51109e'
      })
    });
    assert.strictEqual(auth.connection.authType, AuthType.Identity, 'Incorrect authType set');
    assert.strictEqual(auth.connection.userName, 'ac9fbed5-804c-4362-a369-21a4ec51109e', 'Incorrect userName set');
  });

  it('logs in to Microsoft 365 using user-assigned managed identity when authType identity set', async () => {
    await command.action(logger, {
      options: commandOptionsSchema.parse({
        appId: '00000000-0000-0000-0000-000000000000',
        tenant: '00000000-0000-0000-0000-000000000000',
        authType: 'identity'
      })
    });
    assert.strictEqual(auth.connection.authType, AuthType.Identity, 'Incorrect authType set');
    assert.strictEqual(auth.connection.userName, undefined, 'Incorrect userName set');
  });

  it('logs in to Microsoft 365 using system-assigned managed identity when authType identity set', async () => {
    await command.action(logger, {
      options: commandOptionsSchema.parse({
        authType: 'identity'
      })
    });
    assert.strictEqual(auth.connection.authType, AuthType.Identity, 'Incorrect authType set');
  });

  it('logs in to Microsoft 365 using federated identity when authType federatedIdentity set', async () => {
    await command.action(logger, {
      options: commandOptionsSchema.parse({
        appId: '00000000-0000-0000-0000-000000000000',
        tenant: '00000000-0000-0000-0000-000000000000',
        authType: 'federatedIdentity'
      })
    });
    assert.strictEqual(auth.connection.authType, AuthType.FederatedIdentity, 'Incorrect authType set');
  });

  it('logs in to Microsoft 365 using client secret authType "secret" set', async () => {
    await command.action(logger, {
      options: commandOptionsSchema.parse({
        appId: '00000000-0000-0000-0000-000000000000',
        tenant: '00000000-0000-0000-0000-000000000000',
        authType: 'secret',
        secret: 'unBrEakaBle@123'
      })
    });
    assert.strictEqual(auth.connection.authType, AuthType.Secret, 'Incorrect authType set');
    assert.strictEqual(auth.connection.secret, 'unBrEakaBle@123', 'Incorrect secret set');
  });

  it('logs in to Microsoft 365 using client secret authType "secret" with secret set in CLI config', async () => {
    sinonUtil.restore(config.get);
    sinon.stub(config, 'get').callsFake(setting => {
      if (setting === settingsNames.clientSecret) {
        return 'unBrEakaBle@123';
      }
      else {
        return undefined;
      }
    });
    await command.action(logger, {
      options: commandOptionsSchema.parse({
        appId: '00000000-0000-0000-0000-000000000000',
        tenant: '00000000-0000-0000-0000-000000000000',
        authType: 'secret'
      })
    });
    assert.strictEqual(auth.connection.authType, AuthType.Secret, 'Incorrect authType set');
    assert.strictEqual(auth.connection.secret, 'unBrEakaBle@123', 'Incorrect secret set');
  });

  it('logs in to Microsoft 365 using the specified cloud', async () => {
    await command.action(logger, {
      options: commandOptionsSchema.parse({
        appId: '00000000-0000-0000-0000-000000000000',
        tenant: '00000000-0000-0000-0000-000000000000',
        cloud: 'USGov'
      })
    });
    assert.strictEqual(auth.connection.cloudType, CloudType.USGov);
  });

  it('fails validation if invalid authType specified', () => {
    const actual = commandOptionsSchema.safeParse({
      appId: '00000000-0000-0000-0000-000000000000',
      tenant: '00000000-0000-0000-0000-000000000000',
      authType: 'invalid authType'
    });
    assert.strictEqual(actual.success, false);
  });

  it('fails validation if authType is set to password and userName and password not specified', async () => {
    const actual = await commandOptionsSchema.safeParseAsync({
      appId: '00000000-0000-0000-0000-000000000000',
      tenant: '00000000-0000-0000-0000-000000000000',
      authType: 'password'
    });
    assert.strictEqual(actual.success, false);
  });

  it('fails validation if authType is set to password and userName not specified', async () => {
    const actual = await commandOptionsSchema.safeParseAsync({
      appId: '00000000-0000-0000-0000-000000000000',
      tenant: '00000000-0000-0000-0000-000000000000',
      authType: 'password',
      password: 'password'
    });
    assert.strictEqual(actual.success, false);
  });

  it('fails validation if authType is set to password and password not specified', async () => {
    const actual = await commandOptionsSchema.safeParseAsync({
      appId: '00000000-0000-0000-0000-000000000000',
      tenant: '00000000-0000-0000-0000-000000000000',
      authType: 'password',
      userName: 'user'
    });
    assert.strictEqual(actual.success, false);
  });

  it('fails validation if authType is set to certificate and both certificateFile and certificateBase64Encoded are specified', () => {
    const actual = commandOptionsSchema.safeParse({
      appId: '00000000-0000-0000-0000-000000000000',
      tenant: '00000000-0000-0000-0000-000000000000',
      authType: 'certificate',
      certificateFile: 'certificate',
      certificateBase64Encoded: 'certificateB64',
      thumbprint: 'thumbprint'
    });
    assert.strictEqual(actual.success, false);
  });

  it('fails validation if authType is set to certificate and neither certificateFile nor certificateBase64Encoded are specified', async () => {
    const actual = await commandOptionsSchema.safeParseAsync({
      appId: '00000000-0000-0000-0000-000000000000',
      tenant: '00000000-0000-0000-0000-000000000000',
      authType: 'certificate'
    });
    assert.strictEqual(actual.success, false);
  });

  it('fails validation if authType is set to certificate and certificateFile does not exist', () => {
    sinon.stub(fs, 'existsSync').callsFake(() => false);
    const actual = commandOptionsSchema.safeParse({
      authType: 'certificate',
      certificateFile: 'certificate'
    });
    assert.strictEqual(actual.success, false);
    assert.strictEqual(actual.error?.issues[0].message, 'Certificate file certificate does not exist');
  });

  it('fails validation cloud is set to an invalid value', () => {
    const actual = commandOptionsSchema.safeParse({
      appId: '00000000-0000-0000-0000-000000000000',
      tenant: '00000000-0000-0000-0000-000000000000',
      cloud: 'invalid'
    });
    assert.strictEqual(actual.success, false);
  });

  it('fails validation if connection name is already in use', async () => {
    (auth as any)._allConnections = [
      {
        authType: AuthType.DeviceCode,
        active: true,
        name: 'Contoso',
        identityName: 'alexw@contoso.com',
        identityId: '028de82d-7fd9-476e-a9fd-be9714280ff3',
        identityTenantId: 'db308122-52f3-4241-af92-1734aa6e2e50',
        appId: '31359c7f-bd7e-475c-86db-fdb8c937548e',
        tenant: 'common',
        cloudType: CloudType.Public,
        certificateType: CertificateType.Unknown,
        accessTokens: {
          'https://graph.microsoft.com': {
            expiresOn: '2024-01-22T20:22:54.814Z',
            accessToken: 'abc'
          }
        }
      }
    ];

    try {
      const actual = await commandOptionsSchema.safeParseAsync({
        appId: '00000000-0000-0000-0000-000000000000',
        tenant: '00000000-0000-0000-0000-000000000000',
        authType: 'certificate',
        certificateFile: 'certificate',
        thumbprint: 'thumbprint',
        connectionName: 'Contoso'
      });
      assert.notStrictEqual(actual.success, true);
      assert.strictEqual(actual.error?.issues.find(i => i.path[0] === 'connectionName')?.message, `Connection with name 'Contoso' already exists.`);
    }
    finally {
      (auth as any)._allConnections = [];
    }
  });

  it('passes validation if authType is set to certificate and certificateFile and thumbprint are specified', () => {
    sinon.stub(fs, 'existsSync').callsFake(() => true);
    const actual = commandOptionsSchema.safeParse({
      appId: '00000000-0000-0000-0000-000000000000',
      tenant: '00000000-0000-0000-0000-000000000000',
      authType: 'certificate',
      certificateFile: 'certificate',
      thumbprint: 'thumbprint'
    });
    assert.strictEqual(actual.success, true);
  });

  it('passes validation if authType is set to certificate and certificateFile are specified', () => {
    sinon.stub(fs, 'existsSync').callsFake(() => true);
    const actual = commandOptionsSchema.safeParse({
      appId: '00000000-0000-0000-0000-000000000000',
      tenant: '00000000-0000-0000-0000-000000000000',
      authType: 'certificate',
      certificateFile: 'certificate'
    });
    assert.strictEqual(actual.success, true);
  });

  it('passes validation if authType is set to password and userName and password specified', () => {
    const actual = commandOptionsSchema.safeParse({
      appId: '00000000-0000-0000-0000-000000000000',
      tenant: '00000000-0000-0000-0000-000000000000',
      authType: 'password',
      userName: 'user',
      password: 'password'
    });
    assert.strictEqual(actual.success, true);
  });

  it('passes validation if authType is set to deviceCode and userName and password not specified', () => {
    const actual = commandOptionsSchema.safeParse({
      appId: '00000000-0000-0000-0000-000000000000',
      tenant: '00000000-0000-0000-0000-000000000000',
      authType: 'deviceCode'
    });
    assert.strictEqual(actual.success, true);
  });

  it('passes validation if authType is not set and userName and password not specified', () => {
    const actual = commandOptionsSchema.safeParse({
      appId: '00000000-0000-0000-0000-000000000000',
      tenant: '00000000-0000-0000-0000-000000000000'
    });
    assert.strictEqual(actual.success, true);
  });

  it('passes validation when cloud is set to Public', () => {
    const actual = commandOptionsSchema.safeParse({
      appId: '00000000-0000-0000-0000-000000000000',
      tenant: '00000000-0000-0000-0000-000000000000',
      cloud: 'Public'
    });
    assert.strictEqual(actual.success, true);
  });

  it('passes validation when cloud is set to USGov', () => {
    const actual = commandOptionsSchema.safeParse({
      appId: '00000000-0000-0000-0000-000000000000',
      tenant: '00000000-0000-0000-0000-000000000000',
      cloud: 'USGov'
    });
    assert.strictEqual(actual.success, true);
  });

  it('passes validation when cloud is set to USGovHigh', () => {
    const actual = commandOptionsSchema.safeParse({
      appId: '00000000-0000-0000-0000-000000000000',
      tenant: '00000000-0000-0000-0000-000000000000',
      cloud: 'USGovHigh'
    });
    assert.strictEqual(actual.success, true);
  });

  it('passes validation when cloud is set to USGovDoD', () => {
    const actual = commandOptionsSchema.safeParse({
      appId: '00000000-0000-0000-0000-000000000000',
      tenant: '00000000-0000-0000-0000-000000000000',
      cloud: 'USGovDoD'
    });
    assert.strictEqual(actual.success, true);
  });

  it('passes validation when cloud is set to China', () => {
    const actual = commandOptionsSchema.safeParse({
      appId: '00000000-0000-0000-0000-000000000000',
      tenant: '00000000-0000-0000-0000-000000000000',
      cloud: 'China'
    });
    assert.strictEqual(actual.success, true);
  });

  it('correctly handles error in device code auth flow', async () => {
    sinonUtil.restore(auth.ensureAccessToken);
    sinon.stub(auth, 'ensureAccessToken').callsFake(() => { return Promise.reject(new Error('Error')); });
    await assert.rejects(command.action(logger, {
      options: commandOptionsSchema.parse({
        appId: '00000000-0000-0000-0000-000000000000',
        tenant: '00000000-0000-0000-0000-000000000000'
      })
    }), new CommandError('Error'));
  });

  it('correctly handles error in device code auth flow (debug)', async () => {
    sinonUtil.restore(auth.ensureAccessToken);
    sinon.stub(auth, 'ensureAccessToken').callsFake(() => { return Promise.reject(new Error('Error')); });
    await assert.rejects(command.action(logger, {
      options: commandOptionsSchema.parse({
        appId: '00000000-0000-0000-0000-000000000000',
        tenant: '00000000-0000-0000-0000-000000000000',
        debug: true
      })
    }), new CommandError('Error'));
  });

  it('logs in to Microsoft 365 using browser authentication', async () => {
    await command.action(logger, {
      options: commandOptionsSchema.parse({
        appId: '00000000-0000-0000-0000-000000000000',
        tenant: '00000000-0000-0000-0000-000000000000',
        authType: 'browser'
      })
    });
    assert.strictEqual(auth.connection.authType, AuthType.Browser, 'Incorrect authType set');
  });

  it(`doesn't start the login flow when the CLI is signed in`, async () => {
    const future = new Date();
    future.setSeconds(future.getSeconds() + 10);
    Object.assign(auth.connection, {
      active: true,
      authType: AuthType.DeviceCode,
      appId: '00000000-0000-0000-0000-000000000000',
      tenant: '00000000-0000-0000-0000-000000000000'
    });
    auth.connection.accessTokens[auth.defaultResource] = {
      expiresOn: future.toISOString(),
      accessToken: 'abc'
    };

    await command.action(logger, {
      options: commandOptionsSchema.parse({
        appId: '00000000-0000-0000-0000-000000000000',
        tenant: '00000000-0000-0000-0000-000000000000',
        ensure: true
      })
    });

    assert(deactivateStub.notCalled);
  });

  it(`doesn't start the login flow if the CLI is signed in as a user`, async () => {
    const future = new Date();
    future.setSeconds(future.getSeconds() + 10);
    Object.assign(auth.connection, {
      active: true,
      authType: AuthType.Password,
      userName: 'john.doe@contoso.com',
      password: 'password',
      appId: '00000000-0000-0000-0000-000000000000',
      tenant: '00000000-0000-0000-0000-000000000000'
    });
    auth.connection.accessTokens[auth.defaultResource] = {
      expiresOn: future.toISOString(),
      accessToken: 'abc'
    };

    await command.action(logger, {
      options: commandOptionsSchema.parse({
        appId: '00000000-0000-0000-0000-000000000000',
        tenant: '00000000-0000-0000-0000-000000000000',
        ensure: true,
        authType: 'password',
        userName: 'john.doe@contoso.com',
        password: 'password'
      })
    });

    assert(deactivateStub.notCalled);
  });

  it(`doesn't start the login flow if the CLI is signed in using a certificate`, async () => {
    const future = new Date();
    future.setSeconds(future.getSeconds() + 10);
    Object.assign(auth.connection, {
      active: true,
      authType: AuthType.Certificate,
      certificate: 'certificate',
      appId: '00000000-0000-0000-0000-000000000000',
      tenant: '00000000-0000-0000-0000-000000000000'
    });
    auth.connection.accessTokens[auth.defaultResource] = {
      expiresOn: future.toISOString(),
      accessToken: 'abc'
    };

    sinon.stub(fs, 'existsSync').returns(true);
    sinon.stub(fs, 'readFileSync').returns('certificate');

    await command.action(logger, {
      options: commandOptionsSchema.parse({
        appId: '00000000-0000-0000-0000-000000000000',
        tenant: '00000000-0000-0000-0000-000000000000',
        ensure: true,
        authType: 'certificate',
        certificateFile: 'certificate'
      })
    });

    assert(deactivateStub.notCalled);
  });

  it(`doesn't start the login flow if the CLI is signed in using the specified app and to the specified tenant`, async () => {
    const future = new Date();
    future.setSeconds(future.getSeconds() + 10);
    Object.assign(auth.connection, {
      active: true,
      authType: AuthType.DeviceCode,
      appId: '1cf21ca6-c8f0-4a21-839d-68a09d3a0f55',
      tenant: '973fce64-6409-4843-9328-c2cef0427f4e'
    });
    auth.connection.accessTokens[auth.defaultResource] = {
      expiresOn: future.toISOString(),
      accessToken: 'abc'
    };

    await command.action(logger, {
      options: commandOptionsSchema.parse({
        appId: '1cf21ca6-c8f0-4a21-839d-68a09d3a0f55',
        tenant: '973fce64-6409-4843-9328-c2cef0427f4e',
        ensure: true,
        authType: 'deviceCode'
      })
    });

    assert(deactivateStub.notCalled);
  });

  it(`starts the login flow again when using a different auth type`, async () => {
    const future = new Date();
    future.setSeconds(future.getSeconds() + 10);
    Object.assign(auth.connection, {
      active: true,
      authType: AuthType.Password,
      appId: '00000000-0000-0000-0000-000000000000',
      tenant: '00000000-0000-0000-0000-000000000000',
      userName: 'user@contoso.com',
      password: 'pass@word1'
    });
    auth.connection.accessTokens[auth.defaultResource] = {
      expiresOn: future.toISOString(),
      accessToken: 'abc'
    };

    await command.action(logger, {
      options: commandOptionsSchema.parse({
        appId: '00000000-0000-0000-0000-000000000000',
        tenant: '00000000-0000-0000-0000-000000000000',
        ensure: true,
        authType: 'identity',
        userName: 'ac9fbed5-804c-4362-a369-21a4ec51109e'
      })
    });

    assert(deactivateStub.called);
  });

  it(`starts the login flow again when using a different cloud type`, async () => {
    const future = new Date();
    future.setSeconds(future.getSeconds() + 10);
    Object.assign(auth.connection, {
      active: true,
      authType: AuthType.DeviceCode,
      appId: '00000000-0000-0000-0000-000000000000',
      tenant: '00000000-0000-0000-0000-000000000000',
      cloudType: CloudType.Public
    });
    auth.connection.accessTokens[auth.defaultResource] = {
      expiresOn: future.toISOString(),
      accessToken: 'abc'
    };

    await command.action(logger, {
      options: commandOptionsSchema.parse({
        appId: '00000000-0000-0000-0000-000000000000',
        tenant: '00000000-0000-0000-0000-000000000000',
        ensure: true,
        cloud: 'USGov'
      })
    });

    assert(deactivateStub.called);
  });

  it(`starts the login flow again when using a different app id`, async () => {
    const future = new Date();
    future.setSeconds(future.getSeconds() + 10);
    Object.assign(auth.connection, {
      active: true,
      cloudType: CloudType.Public,
      appId: '1cf21ca6-c8f0-4a21-839d-68a09d3a0f55',
      tenant: '00000000-0000-0000-0000-000000000000'
    });
    auth.connection.accessTokens[auth.defaultResource] = {
      expiresOn: future.toISOString(),
      accessToken: 'abc'
    };

    await command.action(logger, {
      options: commandOptionsSchema.parse({
        appId: 'b059efda-fc9d-49ec-b585-283f5b26202e',
        tenant: '00000000-0000-0000-0000-000000000000',
        ensure: true
      })
    });

    assert(deactivateStub.called);
  });

  it(`starts the login flow again when using a different tenant id`, async () => {
    const future = new Date();
    future.setSeconds(future.getSeconds() + 10);
    Object.assign(auth.connection, {
      active: true,
      appId: '1cf21ca6-c8f0-4a21-839d-68a09d3a0f55',
      tenant: '973fce64-6409-4843-9328-c2cef0427f4e'
    });
    auth.connection.accessTokens[auth.defaultResource] = {
      expiresOn: future.toISOString(),
      accessToken: 'abc'
    };

    await command.action(logger, {
      options: commandOptionsSchema.parse({
        appId: '1cf21ca6-c8f0-4a21-839d-68a09d3a0f55',
        tenant: '7f7993c9-ae48-413a-ae6b-d816a669f602',
        ensure: true
      })
    });

    assert(deactivateStub.called);
  });

  it(`starts the login flow again when using a different username and authType password`, async () => {
    const future = new Date();
    future.setSeconds(future.getSeconds() + 10);
    Object.assign(auth.connection, {
      active: true,
      authType: AuthType.Password,
      userName: 'user@contoso.com',
      password: 'password',
      appId: '00000000-0000-0000-0000-000000000000',
      tenant: '00000000-0000-0000-0000-000000000000'
    });
    auth.connection.accessTokens[auth.defaultResource] = {
      expiresOn: future.toISOString(),
      accessToken: 'abc'
    };

    await command.action(logger, {
      options: commandOptionsSchema.parse({
        appId: '00000000-0000-0000-0000-000000000000',
        tenant: '00000000-0000-0000-0000-000000000000',
        ensure: true,
        authType: 'password',
        userName: 'user1@contoso.com',
        password: 'password'
      })
    });

    assert(deactivateStub.called);
  });

  it(`starts the login flow again when using a different certificate file`, async () => {
    const future = new Date();
    future.setSeconds(future.getSeconds() + 10);
    Object.assign(auth.connection, {
      active: true,
      authType: AuthType.Certificate,
      certificate: 'certificate',
      appId: '00000000-0000-0000-0000-000000000000',
      tenant: '00000000-0000-0000-0000-000000000000'
    });
    auth.connection.accessTokens[auth.defaultResource] = {
      expiresOn: future.toISOString(),
      accessToken: 'abc'
    };

    sinon.stub(fs, 'existsSync').returns(true);
    sinon.stub(fs, 'readFileSync').returns('certificate1');

    await command.action(logger, {
      options: commandOptionsSchema.parse({
        appId: '00000000-0000-0000-0000-000000000000',
        tenant: '00000000-0000-0000-0000-000000000000',
        ensure: true,
        authType: 'certificate',
        certificateFile: 'certificate'
      })
    });

    assert(deactivateStub.called);
  });

  it(`starts the login flow again when using a different username and authType identity`, async () => {
    const future = new Date();
    future.setSeconds(future.getSeconds() + 10);
    Object.assign(auth.connection, {
      active: true,
      authType: AuthType.Identity,
      userName: 'ac9fbed5-804c-4362-a369-21a4ec51109e',
      appId: '00000000-0000-0000-0000-000000000000',
      tenant: '00000000-0000-0000-0000-000000000000'
    });
    auth.connection.accessTokens[auth.defaultResource] = {
      expiresOn: future.toISOString(),
      accessToken: 'abc'
    };

    await command.action(logger, {
      options: commandOptionsSchema.parse({
        appId: '00000000-0000-0000-0000-000000000000',
        tenant: '00000000-0000-0000-0000-000000000000',
        ensure: true,
        authType: 'identity',
        userName: '1cf21ca6-c8f0-4a21-839d-68a09d3a0f55'
      })
    });

    assert(deactivateStub.called);
  });

  it(`starts the login flow again when using a different secret`, async () => {
    const future = new Date();
    future.setSeconds(future.getSeconds() + 10);
    Object.assign(auth.connection, {
      active: true,
      authType: AuthType.Secret,
      secret: 'topSeCr3t@007',
      appId: '00000000-0000-0000-0000-000000000000',
      tenant: '00000000-0000-0000-0000-000000000000'
    });
    auth.connection.accessTokens[auth.defaultResource] = {
      expiresOn: future.toISOString(),
      accessToken: 'abc'
    };

    await command.action(logger, {
      options: commandOptionsSchema.parse({
        appId: '00000000-0000-0000-0000-000000000000',
        tenant: '00000000-0000-0000-0000-000000000000',
        ensure: true,
        authType: 'secret',
        secret: 'topSeCr3t@008'
      })
    });

    assert(deactivateStub.called);
  });

  it(`starts the login flow when the access token expired (Date)`, async () => {
    const past = new Date();
    past.setSeconds(past.getSeconds() - 1);
    Object.assign(auth.connection, {
      active: true,
      authType: AuthType.DeviceCode,
      appId: '00000000-0000-0000-0000-000000000000',
      tenant: '00000000-0000-0000-0000-000000000000'
    });
    auth.connection.accessTokens[auth.defaultResource] = {
      expiresOn: past,
      accessToken: 'abc'
    };

    await command.action(logger, {
      options: commandOptionsSchema.parse({
        appId: '00000000-0000-0000-0000-000000000000',
        tenant: '00000000-0000-0000-0000-000000000000',
        ensure: true
      })
    });

    assert(deactivateStub.called);
  });

  it(`starts the login flow when the access token expired (string)`, async () => {
    const past = new Date();
    past.setSeconds(past.getSeconds() - 1);
    Object.assign(auth.connection, {
      active: true,
      authType: AuthType.DeviceCode,
      appId: '00000000-0000-0000-0000-000000000000',
      tenant: '00000000-0000-0000-0000-000000000000'
    });
    auth.connection.accessTokens[auth.defaultResource] = {
      expiresOn: past.toISOString(),
      accessToken: 'abc'
    };

    await command.action(logger, {
      options: commandOptionsSchema.parse({
        appId: '00000000-0000-0000-0000-000000000000',
        tenant: '00000000-0000-0000-0000-000000000000',
        ensure: true
      })
    });

    assert(deactivateStub.called);
  });

  it(`starts the login flow when the access token has no expiration date (null)`, async () => {
    Object.assign(auth.connection, {
      active: true,
      authType: AuthType.DeviceCode,
      appId: '00000000-0000-0000-0000-000000000000',
      tenant: '00000000-0000-0000-0000-000000000000'
    });
    auth.connection.accessTokens[auth.defaultResource] = {
      expiresOn: null,
      accessToken: 'abc'
    };

    await command.action(logger, {
      options: commandOptionsSchema.parse({
        appId: '00000000-0000-0000-0000-000000000000',
        tenant: '00000000-0000-0000-0000-000000000000',
        ensure: true
      })
    });

    assert(deactivateStub.called);
  });

  it('starts the login flow when ensure is specified and the CLI is not signed in', async () => {
    auth.connection.active = false;
    await command.action(logger, {
      options: commandOptionsSchema.parse({
        appId: '00000000-0000-0000-0000-000000000000',
        tenant: '00000000-0000-0000-0000-000000000000',
        ensure: true
      })
    });
    assert(deactivateStub.called);
  });

  it('correctly handles error when clearing persisted auth information', async () => {
    sinonUtil.restore(auth.clearConnectionInfo);
    sinon.stub(auth, 'clearConnectionInfo').callsFake(() => Promise.reject('An error has occurred'));

    try {
      await command.action(logger, {
        options: commandOptionsSchema.parse({
          appId: '00000000-0000-0000-0000-000000000000',
          tenant: '00000000-0000-0000-0000-000000000000'
        })
      });
    }
    finally {
      sinonUtil.restore([
        auth.clearConnectionInfo
      ]);
    }
  });

  it('correctly handles error when clearing persisted auth information (debug)', async () => {
    sinonUtil.restore(auth.clearConnectionInfo);
    sinon.stub(auth, 'clearConnectionInfo').callsFake(() => Promise.reject('An error has occurred'));

    try {
      await command.action(logger, {
        options: commandOptionsSchema.parse({
          appId: '00000000-0000-0000-0000-000000000000',
          tenant: '00000000-0000-0000-0000-000000000000',
          debug: true
        })
      });
    }
    finally {
      sinonUtil.restore([
        auth.clearConnectionInfo
      ]);
    }
  });

  it('correctly handles error when restoring auth information', async () => {
    sinonUtil.restore(auth.restoreAuth);
    sinon.stub(auth, 'restoreAuth').callsFake(() => Promise.reject('An error has occurred'));
    try {
      await assert.rejects(command.action(logger, {
        options: commandOptionsSchema.parse({
          appId: '00000000-0000-0000-0000-000000000000',
          tenant: '00000000-0000-0000-0000-000000000000',
          debug: true
        })
      } as any), new CommandError('An error has occurred'));
    }
    finally {
      sinonUtil.restore(auth.restoreAuth);
      sinon.stub(auth, 'restoreAuth').resolves();
    }
  });

  it('fails validation if authType is set to secret and secret option is not specified', async () => {
    const actual = await commandOptionsSchema.safeParseAsync({
      appId: '00000000-0000-0000-0000-000000000000',
      tenant: '00000000-0000-0000-0000-000000000000',
      authType: 'secret'
    });
    assert.strictEqual(actual.success, false);
  });

  describe('ensure with connectionName', () => {
    const appId = '00000000-0000-0000-0000-000000000000';
    const tenant = '00000000-0000-0000-0000-000000000000';
    const connectionAppId = '62f53b46-0be3-41a6-9b13-c37fe11c7958';
    const connectionTenant = '70cf0eca-e1e8-4d78-9d03-62ecf811dfc2';
    let switchToConnectionStub: sinon.SinonStub;
    const getConnection = (name: string, expiresOn: string, settings: Partial<Omit<Connection, 'deactivate'>> = {}): Omit<Connection, 'deactivate'> => ({
      authType: AuthType.Browser,
      active: false,
      name: name,
      identityName: 'alexw@contoso.com',
      identityId: '028de82d-7fd9-476e-a9fd-be9714280ff3',
      identityTenantId: 'db308122-52f3-4241-af92-1734aa6e2e50',
      appId: connectionAppId,
      tenant: connectionTenant,
      cloudType: CloudType.Public,
      certificateType: CertificateType.Unknown,
      accessTokens: {
        'https://graph.microsoft.com': {
          expiresOn: expiresOn,
          accessToken: 'abc'
        }
      },
      ...settings
    });
    const getFutureDate = (): string => {
      const future = new Date();
      future.setSeconds(future.getSeconds() + 10);
      return future.toISOString();
    };
    const getPastDate = (): string => {
      const past = new Date();
      past.setSeconds(past.getSeconds() - 1);
      return past.toISOString();
    };

    beforeEach(() => {
      switchToConnectionStub = sinon.stub(auth, 'switchToConnection').callsFake(async connection => {
        Connection.prototype.deactivate.call(auth.connection);
        Object.assign(auth.connection, connection, { active: true });
      });
      Object.assign(auth.connection, {
        active: true,
        name: 'Active',
        authType: AuthType.DeviceCode,
        cloudType: CloudType.Public,
        appId: appId,
        tenant: tenant,
        accessTokens: {
          'https://graph.microsoft.com': {
            expiresOn: getFutureDate(),
            accessToken: 'abc'
          }
        }
      });
    });

    afterEach(() => {
      sinonUtil.restore(auth.switchToConnection);
      (auth as any)._allConnections = [];
    });

    it('passes validation if connection name is already in use and ensure is specified', async () => {
      (auth as any)._allConnections = [getConnection('Contoso', getFutureDate())];
      const actual = await commandOptionsSchema.safeParseAsync({
        appId: appId,
        tenant: tenant,
        connectionName: 'Contoso',
        ensure: true
      });
      assert.strictEqual(actual.success, true);
    });

    it('passes validation using a secret from a stored connection when the authType matches', async () => {
      (auth as any)._allConnections = [getConnection('Contoso', getFutureDate(), {
        authType: AuthType.Secret,
        secret: 'secret'
      })];
      const actual = await commandOptionsSchema.safeParseAsync({
        authType: 'secret',
        connectionName: 'Contoso',
        ensure: true
      });
      assert.strictEqual(actual.success, true);
    });

    it('passes validation using a username and password from a stored connection when the authType matches', async () => {
      (auth as any)._allConnections = [getConnection('Contoso', getFutureDate(), {
        authType: AuthType.Password,
        userName: 'john.doe@contoso.com',
        password: 'password'
      })];
      const actual = await commandOptionsSchema.safeParseAsync({
        authType: 'password',
        connectionName: 'Contoso',
        ensure: true
      });
      assert.strictEqual(actual.success, true);
    });

    it('passes validation using a certificate from a stored connection when the authType matches', async () => {
      (auth as any)._allConnections = [getConnection('Contoso', getFutureDate(), {
        authType: AuthType.Certificate,
        certificate: 'base64'
      })];
      const actual = await commandOptionsSchema.safeParseAsync({
        authType: 'certificate',
        connectionName: 'Contoso',
        ensure: true
      });
      assert.strictEqual(actual.success, true);
    });

    it('fails validation without credentials when changing the stored connection authType', async () => {
      (auth as any)._allConnections = [getConnection('Contoso', getFutureDate(), {
        authType: AuthType.Password,
        userName: 'john.doe@contoso.com',
        password: 'password'
      })];
      const actual = await commandOptionsSchema.safeParseAsync({
        authType: 'secret',
        connectionName: 'Contoso',
        ensure: true
      });
      assert.strictEqual(actual.success, false);
    });

    it('passes validation without appId if the specified connection exists', async () => {
      (auth as any)._allConnections = [getConnection('Contoso', getFutureDate())];
      const actual = await commandOptionsSchema.safeParseAsync({
        connectionName: 'Contoso',
        ensure: true
      });
      assert.strictEqual(actual.success, true);
    });

    it(`fails validation without appId if the specified connection doesn't exist`, async () => {
      (auth as any)._allConnections = [getConnection('Contoso', getFutureDate())];
      const actual = await commandOptionsSchema.safeParseAsync({
        connectionName: 'Fabrikam',
        ensure: true
      });
      assert.strictEqual(actual.success, false);
    });

    it('switches to the specified connection without starting the login flow when it is signed in', async () => {
      const connection = getConnection('Contoso', getFutureDate());
      (auth as any)._allConnections = [connection];
      await command.action(logger, {
        options: await commandOptionsSchema.parseAsync({
          connectionName: 'Contoso',
          ensure: true
        })
      });
      assert(switchToConnectionStub.calledOnceWithExactly(connection));
      assert(deactivateStub.notCalled);
    });

    it('starts the interactive login flow when silent token refresh requires interaction', async () => {
      const connection = getConnection('Contoso', getPastDate());
      (auth as any)._allConnections = [connection];
      sinonUtil.restore(auth.ensureAccessToken);
      const ensureAccessTokenStub = sinon.stub(auth, 'ensureAccessToken');
      ensureAccessTokenStub.onFirstCall().rejects(new InteractionRequiredAuthError('interaction_required', 'correlation-id'));
      ensureAccessTokenStub.onSecondCall().resolves('');
      await command.action(logger, {
        options: await commandOptionsSchema.parseAsync({
          connectionName: 'Contoso',
          ensure: true
        })
      });
      assert.strictEqual(ensureAccessTokenStub.callCount, 2);
      assert(deactivateStub.calledOnce);
      assert.strictEqual(auth.connection.name, 'Contoso');
    });

    it('starts the device code login flow when silent token refresh requires interaction', async () => {
      const connection = getConnection('Contoso', getPastDate(), { authType: AuthType.DeviceCode });
      (auth as any)._allConnections = [connection];
      sinonUtil.restore(auth.ensureAccessToken);
      const ensureAccessTokenStub = sinon.stub(auth, 'ensureAccessToken');
      ensureAccessTokenStub.onFirstCall().rejects(new InteractionRequiredAuthError('interaction_required', 'correlation-id'));
      ensureAccessTokenStub.onSecondCall().resolves('');
      await command.action(logger, {
        options: await commandOptionsSchema.parseAsync({
          connectionName: 'Contoso',
          ensure: true
        })
      });
      assert.strictEqual(ensureAccessTokenStub.callCount, 2);
      assert(deactivateStub.calledOnce);
      assert.strictEqual(auth.connection.authType, AuthType.DeviceCode);
    });

    it('retries password sign-in with the stored credentials when silent refresh requires interaction', async () => {
      const connection = getConnection('Contoso', getPastDate(), {
        authType: AuthType.Password,
        userName: 'john.doe@contoso.com',
        password: 'storedPassword'
      });
      (auth as any)._allConnections = [connection];
      deactivateStub.callThrough();
      sinonUtil.restore(auth.ensureAccessToken);
      const ensureAccessTokenStub = sinon.stub(auth, 'ensureAccessToken');
      ensureAccessTokenStub.onFirstCall().rejects(new InteractionRequiredAuthError('interaction_required', 'correlation-id'));
      ensureAccessTokenStub.onSecondCall().callsFake(async () => {
        assert.strictEqual(auth.connection.active, false);
        assert.strictEqual(auth.connection.authType, AuthType.Password);
        assert.strictEqual(auth.connection.userName, connection.userName);
        assert.strictEqual(auth.connection.password, connection.password);
        auth.connection.identityName = connection.identityName;
        auth.connection.identityId = connection.identityId;
        auth.connection.identityTenantId = connection.identityTenantId;
        return '';
      });
      await command.action(logger, {
        options: await commandOptionsSchema.parseAsync({ connectionName: 'Contoso', ensure: true })
      });
      assert.strictEqual(ensureAccessTokenStub.callCount, 2);
      assert(deactivateStub.calledOnce);
    });

    it('does not retry application sign-in when token acquisition throws an interaction-required error', async () => {
      (auth as any)._allConnections = [getConnection('Contoso', getPastDate(), { authType: AuthType.Secret, secret: 'secret' })];
      const error = new InteractionRequiredAuthError('interaction_required', 'correlation-id');
      sinonUtil.restore(auth.ensureAccessToken);
      const ensureAccessTokenStub = sinon.stub(auth, 'ensureAccessToken').rejects(error);
      await assert.rejects(command.action(logger, {
        options: await commandOptionsSchema.parseAsync({ connectionName: 'Contoso', ensure: true })
      }), actual => actual === error);
      assert(ensureAccessTokenStub.calledOnce);
      assert(deactivateStub.notCalled);
    });

    it('propagates unrelated errors when refreshing the stored connection token', async () => {
      const connection = getConnection('Contoso', getPastDate());
      (auth as any)._allConnections = [connection];
      sinonUtil.restore(auth.ensureAccessToken);
      sinon.stub(auth, 'ensureAccessToken').rejects(new Error('Authentication failed'));
      await assert.rejects(command.action(logger, {
        options: await commandOptionsSchema.parseAsync({
          connectionName: 'Contoso',
          ensure: true
        })
      }), /Authentication failed/);
      assert(deactivateStub.notCalled);
    });

    it(`switches to the specified connection and refreshes its access token using the connection's settings when the token expired`, async () => {
      const connection = getConnection('Contoso', getPastDate());
      (auth as any)._allConnections = [connection];
      sinonUtil.restore(auth.ensureAccessToken);
      const ensureAccessTokenStub = sinon.stub(auth, 'ensureAccessToken').callsFake(async () => {
        assert.strictEqual(auth.connection.name, connection.name);
        assert.strictEqual(auth.connection.appId, connectionAppId);
        assert.strictEqual(auth.connection.tenant, connectionTenant);
        assert.strictEqual(auth.connection.authType, AuthType.Browser);
        return '';
      });
      await command.action(logger, {
        options: await commandOptionsSchema.parseAsync({
          connectionName: 'Contoso',
          ensure: true
        })
      });
      assert(switchToConnectionStub.calledOnceWithExactly(connection));
      assert(ensureAccessTokenStub.calledOnceWithExactly('https://graph.microsoft.com', logger, false, false, true));
      assert(deactivateStub.notCalled);
    });

    it(`doesn't switch connections when the specified connection is the active one`, async () => {
      auth.connection.name = 'Contoso';
      await command.action(logger, {
        options: await commandOptionsSchema.parseAsync({
          appId: appId,
          tenant: tenant,
          authType: 'deviceCode',
          connectionName: 'Contoso',
          ensure: true
        })
      });
      assert(switchToConnectionStub.notCalled);
      assert(deactivateStub.notCalled);
    });

    it('switches to the specified connection in a different cloud than the active one without specifying the cloud', async () => {
      const connection = getConnection('ContosoGov', getFutureDate(), {
        cloudType: CloudType.USGovHigh,
        accessTokens: {
          'https://graph.microsoft.us': {
            expiresOn: getFutureDate(),
            accessToken: 'abc'
          }
        }
      });
      (auth as any)._allConnections = [connection];
      sinonUtil.restore(auth.ensureAccessToken);
      const ensureAccessTokenStub = sinon.stub(auth, 'ensureAccessToken').callsFake(async resource => {
        assert.strictEqual(resource, 'https://graph.microsoft.us');
        assert.strictEqual(auth.connection.name, connection.name);
        assert.strictEqual(auth.connection.cloudType, CloudType.USGovHigh);
        return '';
      });
      await command.action(logger, {
        options: await commandOptionsSchema.parseAsync({
          connectionName: 'ContosoGov',
          ensure: true
        })
      });
      assert(switchToConnectionStub.calledOnceWithExactly(connection));
      assert(ensureAccessTokenStub.calledOnce);
      assert(deactivateStub.notCalled);
    });

    it(`starts the login flow when the specified cloud differs from the specified connection's cloud`, async () => {
      (auth as any)._allConnections = [getConnection('ContosoGov', getFutureDate(), { cloudType: CloudType.USGovHigh })];
      await command.action(logger, {
        options: await commandOptionsSchema.parseAsync({
          cloud: 'Public',
          connectionName: 'ContosoGov',
          ensure: true
        })
      });
      assert(switchToConnectionStub.notCalled);
      assert(deactivateStub.called);
      assert.strictEqual(auth.connection.cloudType, CloudType.Public);
      assert.strictEqual(auth.connection.appId, connectionAppId);
      assert.strictEqual(auth.connection.tenant, connectionTenant);
    });

    it(`starts the login flow using the specified connection's settings and replaces it when the specified appId differs`, async () => {
      (auth as any)._allConnections = [getConnection('Contoso', getFutureDate())];
      await command.action(logger, {
        options: await commandOptionsSchema.parseAsync({
          appId: appId,
          connectionName: 'Contoso',
          ensure: true
        })
      });
      assert(switchToConnectionStub.notCalled);
      assert(deactivateStub.called);
      assert.strictEqual(auth.connection.authType, AuthType.Browser);
      assert.strictEqual(auth.connection.appId, appId);
      assert.strictEqual(auth.connection.tenant, connectionTenant);
      sinon.assert.calledWithExactly(auth.ensureAccessToken as sinon.SinonStub, 'https://graph.microsoft.com', logger, false, false, true);
      assert.strictEqual((await auth.getAllConnections())[0].name, 'Contoso');
    });

    it(`doesn't reuse the specified connection's credentials when the specified authType differs`, async () => {
      (auth as any)._allConnections = [getConnection('Contoso', getFutureDate(), {
        authType: AuthType.Password,
        userName: 'john.doe@contoso.com',
        password: 'password'
      })];
      await command.action(logger, {
        options: await commandOptionsSchema.parseAsync({
          authType: 'certificate',
          certificateBase64Encoded: 'base64',
          connectionName: 'Contoso',
          ensure: true
        })
      });
      assert(deactivateStub.called);
      assert.strictEqual(auth.connection.authType, AuthType.Certificate);
      assert.strictEqual(auth.connection.certificate, 'base64');
      assert.strictEqual(auth.connection.password, undefined);
      assert.strictEqual(auth.connection.appId, connectionAppId);
    });

    it('switches to the specified connection using a certificate when no options are specified', async () => {
      const connection = getConnection('Contoso', getFutureDate(), {
        authType: AuthType.Certificate,
        certificate: 'base64',
        thumbprint: 'thumbprint'
      });
      (auth as any)._allConnections = [connection];
      await command.action(logger, {
        options: await commandOptionsSchema.parseAsync({
          connectionName: 'Contoso',
          ensure: true
        })
      });
      assert(switchToConnectionStub.calledOnceWithExactly(connection));
      assert(deactivateStub.notCalled);
    });

    it('starts the login flow when the specified certificate differs from the specified connection\'s certificate', async () => {
      (auth as any)._allConnections = [getConnection('Contoso', getFutureDate(), {
        authType: AuthType.Certificate,
        certificate: 'base64',
        thumbprint: 'thumbprint'
      })];
      sinon.stub(fs, 'existsSync').returns(true);
      sinon.stub(fs, 'readFileSync').returns('other');
      await command.action(logger, {
        options: await commandOptionsSchema.parseAsync({
          certificateFile: 'certificate.pfx',
          connectionName: 'Contoso',
          ensure: true
        })
      });
      assert(switchToConnectionStub.notCalled);
      assert(deactivateStub.called);
      assert.strictEqual(auth.connection.thumbprint, undefined);
    });

    it('starts the login flow when the specified base64 certificate differs from the specified connection certificate', async () => {
      (auth as any)._allConnections = [getConnection('Contoso', getFutureDate(), {
        authType: AuthType.Certificate,
        certificate: 'base64',
        thumbprint: 'thumbprint'
      })];
      await command.action(logger, {
        options: await commandOptionsSchema.parseAsync({
          certificateBase64Encoded: 'other',
          thumbprint: 'otherThumbprint',
          connectionName: 'Contoso',
          ensure: true
        })
      });
      assert(switchToConnectionStub.notCalled);
      assert(deactivateStub.called);
      assert.strictEqual(auth.connection.certificate, 'other');
      assert.strictEqual(auth.connection.thumbprint, 'otherThumbprint');
    });

    it('starts the login flow when only the password of the stored password connection changes', async () => {
      const connection = getConnection('Contoso', getFutureDate(), {
        authType: AuthType.Password,
        userName: 'john.doe@contoso.com',
        password: 'storedPassword'
      });
      (auth as any)._allConnections = [connection];
      await command.action(logger, {
        options: await commandOptionsSchema.parseAsync({ connectionName: 'Contoso', ensure: true, password: 'newPassword' })
      });
      assert(switchToConnectionStub.notCalled);
      assert(deactivateStub.calledOnce);
      assert.strictEqual(auth.connection.userName, connection.userName);
      assert.strictEqual(auth.connection.password, 'newPassword');
    });

    for (const [option, value] of [['password', ''], ['thumbprint', 'newThumbprint']] as const) {
      it(`starts the login flow when only the stored certificate ${option} changes`, async () => {
        const connection = getConnection('Contoso', getFutureDate(), {
          authType: AuthType.Certificate,
          certificate: 'base64',
          password: 'storedPassword',
          thumbprint: 'storedThumbprint'
        });
        (auth as any)._allConnections = [connection];
        await command.action(logger, {
          options: await commandOptionsSchema.parseAsync({ connectionName: 'Contoso', ensure: true, [option]: value })
        });
        assert(switchToConnectionStub.notCalled);
        assert(deactivateStub.calledOnce);
        assert.strictEqual(auth.connection.certificate, connection.certificate);
        assert.strictEqual(auth.connection[option], value);
      });
    }

    it(`doesn't reuse the specified connection's certificate when the specified authType differs`, async () => {
      (auth as any)._allConnections = [getConnection('Contoso', getFutureDate(), {
        authType: AuthType.Certificate,
        certificate: 'base64',
        thumbprint: 'thumbprint'
      })];
      await command.action(logger, {
        options: await commandOptionsSchema.parseAsync({
          authType: 'deviceCode',
          connectionName: 'Contoso',
          ensure: true
        })
      });
      assert(switchToConnectionStub.notCalled);
      assert(deactivateStub.called);
      assert.strictEqual(auth.connection.authType, AuthType.DeviceCode);
      assert.strictEqual(auth.connection.appId, connectionAppId);
    });

    it('starts the login flow when the specified secret differs from the specified connection\'s secret', async () => {
      (auth as any)._allConnections = [getConnection('Contoso', getFutureDate(), {
        authType: AuthType.Secret,
        secret: 'secret'
      })];
      await command.action(logger, {
        options: await commandOptionsSchema.parseAsync({
          secret: 'newSecret',
          connectionName: 'Contoso',
          ensure: true
        })
      });
      assert(switchToConnectionStub.notCalled);
      assert(deactivateStub.called);
      assert.strictEqual(auth.connection.authType, AuthType.Secret);
      assert.strictEqual(auth.connection.secret, 'newSecret');
      assert.strictEqual(auth.connection.tenant, connectionTenant);
    });

    it('starts the login flow when the specified connection does not exist', async () => {
      (auth as any)._allConnections = [getConnection('Contoso', getFutureDate())];
      await command.action(logger, {
        options: await commandOptionsSchema.parseAsync({
          appId: appId,
          tenant: tenant,
          connectionName: 'Fabrikam',
          ensure: true
        })
      });
      assert(switchToConnectionStub.notCalled);
      assert(deactivateStub.called);
      assert.strictEqual(auth.connection.appId, appId);
      assert.strictEqual((auth as any)._allConnections.length, 1);
    });
  });
});
