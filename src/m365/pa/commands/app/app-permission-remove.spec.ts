import assert from 'assert';
import sinon from 'sinon';
import auth from '../../../../Auth.js';
import { CommandError } from '../../../../Command.js';
import { cli } from '../../../../cli/cli.js';
import { getDefaultSettingValue } from '../../../../settingsNames.js';
import { CommandInfo } from '../../../../cli/CommandInfo.js';
import { Logger } from '../../../../cli/Logger.js';
import request from '../../../../request.js';
import { telemetry } from '../../../../telemetry.js';
import { entraGroup } from '../../../../utils/entraGroup.js';
import { entraUser } from '../../../../utils/entraUser.js';
import { accessToken } from '../../../../utils/accessToken.js';
import { pid } from '../../../../utils/pid.js';
import { session } from '../../../../utils/session.js';
import { sinonUtil } from '../../../../utils/sinonUtil.js';
import commands from '../../commands.js';
import command, { options } from './app-permission-remove.js';

describe(commands.APP_PERMISSION_REMOVE, () => {
  let log: string[];
  let logger: Logger;
  let commandInfo: CommandInfo;
  let commandOptionsSchema: typeof options;
  let promptIssued: boolean = false;

  const validEnvironmentName = 'Default-6a2903af-9c03-4c02-a50b-e7419599925b';
  const validAppName = '784670e6-199a-4993-ae13-4b6747a0cd5d';
  const validUserId = 'd2481133-e3ed-4add-836d-6e200969dd03';
  const validUserName = 'john.doe@contoso.com';
  const validGroupId = 'c6c4b4e0-cd72-4d64-8ec2-cfbd0388ec16';
  const validGroupName = 'CLI Group';
  const appPermissionRemoveResponse = { put: [] };
  const groupResponse = {
    "id": validGroupId,
    "deletedDateTime": null,
    "classification": null,
    "createdDateTime": "2017-11-29T03:27:05Z",
    "description": "This is the Contoso Finance Group. Please come here and check out the latest news, posts, files, and more.",
    "displayName": "Finance",
    "groupTypes": [
      "Unified"
    ],
    "mail": "finance@contoso.onmicrosoft.com",
    "mailEnabled": true,
    "mailNickname": "finance",
    "onPremisesLastSyncDateTime": null,
    "onPremisesProvisioningErrors": [],
    "onPremisesSecurityIdentifier": null,
    "onPremisesSyncEnabled": null,
    "preferredDataLocation": null,
    "proxyAddresses": [
      "SMTP:finance@contoso.onmicrosoft.com"
    ],
    "renewedDateTime": "2017-11-29T03:27:05Z",
    "securityEnabled": false,
    "visibility": "Public"
  };
  const tenantId = '174290ec-373f-4d4c-89ea-9801dad0acd9';

  before(() => {
    sinon.stub(auth, 'restoreAuth').resolves();
    sinon.stub(telemetry, 'trackEvent').resolves();
    sinon.stub(pid, 'getProcessName').returns('');
    sinon.stub(session, 'getId').returns('');
    sinon.stub(accessToken, 'assertAccessTokenType').returns();
    auth.connection.accessTokens[auth.defaultResource] = {
      expiresOn: '123',
      accessToken: 'abc'
    };
    auth.connection.active = true;
    commandInfo = cli.getCommandInfo(command);
    commandOptionsSchema = commandInfo.command.getSchemaToParse() as typeof options;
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

    sinon.stub(cli, 'promptForConfirmation').callsFake(async () => {
      promptIssued = true;
      return false;
    });

    promptIssued = false;

    sinon.stub(accessToken, 'getTenantIdFromAccessToken').returns(tenantId);
    sinon.stub(cli, 'getSetting').callsFake((settingName) => getDefaultSettingValue(settingName));
  });

  afterEach(() => {
    sinonUtil.restore([
      request.post,
      cli.getSetting,
      cli.promptForConfirmation,
      entraUser.getUserIdByUpn,
      entraGroup.getGroupByDisplayName,
      accessToken.getTenantIdFromAccessToken
    ]);
  });

  after(() => {
    sinon.restore();
    auth.connection.active = false;
    auth.connection.accessTokens = {};
  });

  it('has correct name', () => {
    assert.strictEqual(command.name, commands.APP_PERMISSION_REMOVE);
  });

  it('has a description', () => {
    assert.notStrictEqual(command.description, null);
  });

  it('fails validation if appName is not a GUID', () => {
    const actual = commandOptionsSchema.safeParse({ appName: 'invalid', userId: validUserId, force: true });
    assert.strictEqual(actual.success, false);
  });

  it('passes validation if appName is a valid GUID', () => {
    const actual = commandOptionsSchema.safeParse({ appName: validAppName, userId: validUserId, force: true });
    assert.strictEqual(actual.success, true);
  });

  it('fails validation if userId is not a GUID', () => {
    const actual = commandOptionsSchema.safeParse({ appName: validAppName, userId: 'invalid', force: true });
    assert.strictEqual(actual.success, false);
  });

  it('passes validation if userId is a valid GUID', () => {
    const actual = commandOptionsSchema.safeParse({ appName: validAppName, userId: validUserId, force: true });
    assert.strictEqual(actual.success, true);
  });

  it('fails validation if userName is not a valid UPN', () => {
    const actual = commandOptionsSchema.safeParse({ appName: validAppName, userName: 'John Doe', force: true });
    assert.strictEqual(actual.success, false);
  });

  it('passes validation if userName is a valid UPN', () => {
    const actual = commandOptionsSchema.safeParse({ appName: validAppName, userName: validUserName, force: true });
    assert.strictEqual(actual.success, true);
  });

  it('fails validation if groupId is not a GUID', () => {
    const actual = commandOptionsSchema.safeParse({ appName: validAppName, groupId: 'invalid', force: true });
    assert.strictEqual(actual.success, false);
  });

  it('passes validation if groupId is a valid GUID', () => {
    const actual = commandOptionsSchema.safeParse({ appName: validAppName, groupId: validGroupId, force: true });
    assert.strictEqual(actual.success, true);
  });

  it('fails validation if asAdmin is used without environmentName', () => {
    const actual = commandOptionsSchema.safeParse({ appName: validAppName, asAdmin: true, userId: validUserId, force: true });
    assert.strictEqual(actual.success, false);
  });

  it('fails validation if environmentName is used without asAdmin', () => {
    const actual = commandOptionsSchema.safeParse({ appName: validAppName, environmentName: validEnvironmentName, userId: validUserId, force: true });
    assert.strictEqual(actual.success, false);
  });

  it('passes validation if environmentName is used with asAdmin', () => {
    const actual = commandOptionsSchema.safeParse({ appName: validAppName, environmentName: validEnvironmentName, userId: validUserId, asAdmin: true, force: true });
    assert.strictEqual(actual.success, true);
  });

  it('fails validation with unknown options', () => {
    const actual = commandOptionsSchema.safeParse({ appName: validAppName, userId: validUserId, force: true, unknownOption: 'value' });
    assert.strictEqual(actual.success, false);
  });

  it('prompts before removing the specified Microsoft Power App permission when force option not passed', async () => {
    sinon.stub(request, 'post').resolves();

    await command.action(logger, {
      options: commandOptionsSchema.parse({
        appName: validAppName,
        userId: validUserId
      })
    });

    assert(promptIssued);
  });

  it('removes permissions for a Power App by using user ID', async () => {
    const postStub = sinon.stub(request, 'post').callsFake(async (opts) => {
      if (opts.url === `https://api.powerapps.com/providers/Microsoft.PowerApps/apps/${validAppName}/modifyPermissions?api-version=2022-11-01`) {
        return appPermissionRemoveResponse;
      }

      throw 'Invalid request';
    });

    const requestBody = {
      delete: [{ id: validUserId }]
    };

    await command.action(logger, { options: commandOptionsSchema.parse({ verbose: true, appName: validAppName, userId: validUserId, force: true }) });
    assert.deepStrictEqual(postStub.lastCall.args[0].data, requestBody);
  });

  it('removes the permissions for the Power App for everyone and asks for confirmation', async () => {
    const postStub = sinon.stub(request, 'post').callsFake(async (opts) => {
      if (opts.url === `https://api.powerapps.com/providers/Microsoft.PowerApps/apps/${validAppName}/modifyPermissions?api-version=2022-11-01`) {
        return appPermissionRemoveResponse;
      }

      throw 'Invalid request';
    });

    sinonUtil.restore(cli.promptForConfirmation);
    sinon.stub(cli, 'promptForConfirmation').resolves(true);

    const requestBody = {
      delete: [{ id: `tenant-${tenantId}` }]
    };

    await command.action(logger, { options: commandOptionsSchema.parse({ appName: validAppName, tenant: true }) });
    assert.deepStrictEqual(postStub.lastCall.args[0].data, requestBody);
  });

  it('removes permissions for a Power App by using group ID', async () => {
    const postStub = sinon.stub(request, 'post').callsFake(async (opts) => {
      if (opts.url === `https://api.powerapps.com/providers/Microsoft.PowerApps/apps/${validAppName}/modifyPermissions?api-version=2022-11-01`) {
        return appPermissionRemoveResponse;
      }

      throw 'Invalid request';
    });

    const requestBody = {
      delete: [{ id: validGroupId }]
    };

    await command.action(logger, { options: commandOptionsSchema.parse({ verbose: true, appName: validAppName, groupId: validGroupId, force: true }) });
    assert.deepStrictEqual(postStub.lastCall.args[0].data, requestBody);
  });

  it('removes permissions for a Power App for everyone', async () => {
    const postStub = sinon.stub(request, 'post').callsFake(async (opts) => {
      if (opts.url === `https://api.powerapps.com/providers/Microsoft.PowerApps/apps/${validAppName}/modifyPermissions?api-version=2022-11-01`) {
        return appPermissionRemoveResponse;
      }

      throw 'Invalid request';
    });

    const requestBody = {
      delete: [{ id: `tenant-${tenantId}` }]
    };

    await command.action(logger, { options: commandOptionsSchema.parse({ verbose: true, appName: validAppName, tenant: true, force: true }) });
    assert.deepStrictEqual(postStub.lastCall.args[0].data, requestBody);
  });

  it('removes permissions for a Power App by using UPN', async () => {
    sinon.stub(entraUser, 'getUserIdByUpn').resolves(validUserId);

    const postStub = sinon.stub(request, 'post').callsFake(async (opts) => {
      if (opts.url === `https://api.powerapps.com/providers/Microsoft.PowerApps/apps/${validAppName}/modifyPermissions?api-version=2022-11-01`) {
        return appPermissionRemoveResponse;
      }

      throw 'Invalid request';
    });

    const requestBody = {
      delete: [{ id: validUserId }]
    };

    await command.action(logger, { options: commandOptionsSchema.parse({ verbose: true, appName: validAppName, userName: validUserName, force: true }) });
    assert.deepStrictEqual(postStub.lastCall.args[0].data, requestBody);
  });

  it('removes permissions for a Power App by using group name', async () => {
    sinon.stub(entraGroup, 'getGroupByDisplayName').resolves(groupResponse);

    const postStub = sinon.stub(request, 'post').callsFake(async (opts) => {
      if (opts.url === `https://api.powerapps.com/providers/Microsoft.PowerApps/apps/${validAppName}/modifyPermissions?api-version=2022-11-01`) {
        return appPermissionRemoveResponse;
      }

      throw 'Invalid request';
    });

    const requestBody = {
      delete: [{ id: validGroupId }]
    };

    await command.action(logger, { options: commandOptionsSchema.parse({ verbose: true, appName: validAppName, groupName: validGroupName, force: true }) });
    assert.deepStrictEqual(postStub.lastCall.args[0].data, requestBody);
  });

  it('removes permissions for a Power App by using user ID and running as admin', async () => {
    const postStub = sinon.stub(request, 'post').callsFake(async (opts) => {
      if (opts.url === `https://api.powerapps.com/providers/Microsoft.PowerApps/scopes/admin/environments/${validEnvironmentName}/apps/${validAppName}/modifyPermissions?api-version=2022-11-01`) {
        return appPermissionRemoveResponse;
      }

      throw 'Invalid request';
    });

    const requestBody = {
      delete: [{ id: validUserId }]
    };

    await command.action(logger, { options: commandOptionsSchema.parse({ appName: validAppName, userId: validUserId, environmentName: validEnvironmentName, asAdmin: true, force: true }) });
    assert.deepStrictEqual(postStub.lastCall.args[0].data, requestBody);
  });

  it('correctly handles API OData error', async () => {
    const errorMessage = `The specified user with user id ${validUserId} does not exist`;
    sinon.stub(request, 'post').rejects({
      error: {
        error: {
          message: errorMessage
        }
      }
    });

    await assert.rejects(command.action(logger, { options: commandOptionsSchema.parse({ appName: validAppName, userId: validUserId, force: true }) }),
      new CommandError(errorMessage));
  });
});
