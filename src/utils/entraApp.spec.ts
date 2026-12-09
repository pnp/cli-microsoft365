import assert from 'assert';
import sinon from 'sinon';
import { entraApp } from './entraApp.js';
import { cli } from '../cli/cli.js';
import request from '../request.js';
import { sinonUtil } from './sinonUtil.js';
import { formatting } from './formatting.js';
import { settingsNames } from '../settingsNames.js';
import { Logger } from '../cli/Logger.js';

describe('utils/entraApp', () => {
  const appObjectId = 'fc33aa61-cf0e-46b6-9506-f633347202ab';
  const appId = '7f5df2f4-9ed6-4df7-86d7-eefbfc4ab091';
  const appName = 'ContosoApp';
  const secondAppObjectId = 'fc33aa61-cf0e-1234-9506-f633347202ac';
  const logger: Logger = {
    log: async () => { },
    logRaw: async () => { },
    logToStderr: async () => { }
  };

  afterEach(() => {
    sinonUtil.restore([
      request.get,
      request.post,
      cli.getSettingWithDefaultValue,
      cli.handleMultipleResultsFound
    ]);
    entraApp.appPermissions = [];
  });

  it('correctly get single app object id by appId using getAppRegistrationByAppId', async () => {
    sinon.stub(request, 'get').callsFake(async opts => {
      if (opts.url === `https://graph.microsoft.com/v1.0/applications?$filter=appId eq '${appId}'`) {
        return {
          value: [
            {
              id: appObjectId
            }
          ]
        };
      }

      return 'Invalid Request';
    });

    const actual = await entraApp.getAppRegistrationByAppId(appId);
    assert.deepStrictEqual(actual.id, appObjectId);
  });

  it('correctly get single app object id by appId using getAppRegistrationByAppName', async () => {
    sinon.stub(request, 'get').callsFake(async opts => {
      if (opts.url === `https://graph.microsoft.com/v1.0/applications?$filter=displayName eq '${formatting.encodeQueryParameter(appName)}'`) {
        return {
          value: [
            {
              id: appObjectId
            }
          ]
        };
      }

      return 'Invalid Request';
    });

    const actual = await entraApp.getAppRegistrationByAppName(appName);
    assert.deepStrictEqual(actual.id, appObjectId);
  });

  it('correctly get single app by appObjectId using getAppRegistrationByObjectId', async () => {
    sinon.stub(request, 'get').callsFake(async opts => {
      if (opts.url === `https://graph.microsoft.com/v1.0/applications/${appObjectId}`) {
        return {
          id: appObjectId,
          displayName: appName
        };
      }

      return 'Invalid Request';
    });

    const actual = await entraApp.getAppRegistrationByObjectId(appObjectId);
    assert.deepStrictEqual(actual.displayName, appName);
  });

  it('correctly get single app with specified properties by appObjectId using getAppRegistrationByObjectId', async () => {
    sinon.stub(request, 'get').callsFake(async opts => {
      if (opts.url === `https://graph.microsoft.com/v1.0/applications/${appObjectId}?$select=id,displayName`) {
        return {
          id: appObjectId,
          displayName: appName
        };
      }

      return 'Invalid Request';
    });

    const actual = await entraApp.getAppRegistrationByObjectId(appObjectId, ["id", "displayName"]);
    assert.deepStrictEqual(actual.displayName, appName);
  });

  it('throws error message when no application was found using getAppRegistrationByObjectId', async () => {
    const error = { response: { status: 404 } };
    sinon.stub(request, 'get').rejects(error);

    await assert.rejects(entraApp.getAppRegistrationByObjectId(appObjectId),
      new Error(`App with objectId '${appObjectId}' not found in Microsoft Entra ID.`));
  });

  it('handles selecting single application when multiple applications with the specified name found using getAppRegistrationByAppName and cli is set to prompt', async () => {
    sinon.stub(request, 'get').callsFake(async opts => {
      if (opts.url === `https://graph.microsoft.com/v1.0/applications?$filter=displayName eq '${formatting.encodeQueryParameter(appName)}'&$select=id`) {
        return {
          value: [
            { id: appObjectId },
            { id: secondAppObjectId }
          ]
        };
      }

      return 'Invalid Request';
    });

    sinon.stub(cli, 'handleMultipleResultsFound').resolves({ id: secondAppObjectId });

    const actual = await entraApp.getAppRegistrationByAppName(appName, ['id']);
    assert.deepStrictEqual(actual.id, secondAppObjectId);
  });

  it('throws error message when no application was found using getAppRegistrationByAppId', async () => {
    sinon.stub(request, 'get').callsFake(async (opts) => {
      if (opts.url === `https://graph.microsoft.com/v1.0/applications?$filter=appId eq '${appId}'&$select=id,displayName`) {
        return { value: [] };
      }

      throw 'Invalid Request';
    });

    await assert.rejects(entraApp.getAppRegistrationByAppId(appId, ['id', 'displayName']),
      new Error(`App with appId '${appId}' not found in Microsoft Entra ID.`));
  });

  it('throws error message when no application was found using getAppRegistrationByAppName', async () => {
    sinon.stub(request, 'get').callsFake(async (opts) => {
      if (opts.url === `https://graph.microsoft.com/v1.0/applications?$filter=displayName eq '${formatting.encodeQueryParameter(appName)}'&$select=id`) {
        return { value: [] };
      }

      throw 'Invalid Request';
    });

    await assert.rejects(entraApp.getAppRegistrationByAppName(appName, ['id']),
      new Error(`App with name '${appName}' not found in Microsoft Entra ID.`));
  });

  it('throws error message when multiple applications were found using getAppRegistrationByAppName', async () => {
    sinon.stub(cli, 'getSettingWithDefaultValue').callsFake((settingName, defaultValue) => {
      if (settingName === settingsNames.prompt) {
        return false;
      }

      return defaultValue;
    });

    sinon.stub(request, 'get').callsFake(async opts => {
      if (opts.url === `https://graph.microsoft.com/v1.0/applications?$filter=displayName eq '${formatting.encodeQueryParameter(appName)}'&$select=id,displayName`) {
        return {
          value: [
            {
              id: appObjectId,
              displayName: appName
            },
            {
              id: secondAppObjectId,
              displayName: appName
            }
          ]
        };
      }

      return 'Invalid Request';
    });

    await assert.rejects(entraApp.getAppRegistrationByAppName(appName, ['id', 'displayName']), Error(`Multiple apps with name '${appName}' found in Microsoft Entra ID. Found: ${appObjectId}, ${secondAppObjectId}.`));
  });

  it('creates the Power Platform API service principal when it is missing while resolving APIs', async () => {
    const graphServicePrincipal = {
      appId: '00000003-0000-0000-c000-000000000000',
      appRoles: [],
      id: 'b0d4a8f6-8e25-4ddf-8a4e-0f4c6a2b3f01',
      oauth2PermissionScopes: [{ id: 'e1fe6dd8-ba31-4d61-89e7-88639da4683d', value: 'User.Read' }],
      servicePrincipalNames: ['https://graph.microsoft.com']
    };
    const powerPlatformServicePrincipal = {
      appId: '8578e004-a5c6-46e7-913e-12f58912df43',
      appRoles: [],
      id: '2f5a3a0e-7a4b-4c3c-9f0a-6b1d2e3f4a5b',
      oauth2PermissionScopes: [{ id: '5c8f6a3d-1e2b-4c7d-9a0f-3b4e5d6c7a8b', value: 'PowerPages.Websites.Read' }],
      servicePrincipalNames: ['https://api.powerplatform.com', '8578e004-a5c6-46e7-913e-12f58912df43']
    };
    sinon.stub(request, 'get').callsFake(async opts => {
      if (opts.url === 'https://graph.microsoft.com/v1.0/myorganization/servicePrincipals?$select=appId,appRoles,id,oauth2PermissionScopes,servicePrincipalNames') {
        return { value: [graphServicePrincipal] };
      }

      throw 'Invalid request';
    });
    const postStub = sinon.stub(request, 'post').callsFake(async opts => {
      if (opts.url === 'https://graph.microsoft.com/v1.0/myorganization/servicePrincipals' && opts.data.appId === powerPlatformServicePrincipal.appId) {
        return powerPlatformServicePrincipal;
      }

      throw 'Invalid request';
    });

    const actual = await entraApp.resolveApis({
      options: {
        apisDelegated: 'https://graph.microsoft.com/User.Read,https://api.powerplatform.com/PowerPages.Websites.Read',
        implicitFlow: false,
        multitenant: false
      },
      logger,
      verbose: true,
      debug: false
    });

    assert.strictEqual(postStub.callCount, 1);
    assert.deepStrictEqual(actual, [
      { resourceAppId: graphServicePrincipal.appId, resourceAccess: [{ id: graphServicePrincipal.oauth2PermissionScopes[0].id, type: 'Scope' }] },
      { resourceAppId: powerPlatformServicePrincipal.appId, resourceAccess: [{ id: powerPlatformServicePrincipal.oauth2PermissionScopes[0].id, type: 'Scope' }] }
    ]);
  });

  it('does not create the Power Platform API service principal when it already exists while resolving APIs', async () => {
    const powerPlatformServicePrincipal = {
      appId: '8578e004-a5c6-46e7-913e-12f58912df43',
      appRoles: [{ id: '5c8f6a3d-1e2b-4c7d-9a0f-3b4e5d6c7a8b', value: 'PowerPages.Websites.Read' }],
      id: '2f5a3a0e-7a4b-4c3c-9f0a-6b1d2e3f4a5b',
      oauth2PermissionScopes: [],
      servicePrincipalNames: ['https://api.powerplatform.com/']
    };
    sinon.stub(request, 'get').callsFake(async opts => {
      if (opts.url === 'https://graph.microsoft.com/v1.0/myorganization/servicePrincipals?$select=appId,appRoles,id,oauth2PermissionScopes,servicePrincipalNames') {
        return { value: [powerPlatformServicePrincipal] };
      }

      throw 'Invalid request';
    });
    const postStub = sinon.stub(request, 'post').rejects('Unexpected POST request');

    const actual = await entraApp.resolveApis({
      options: {
        apisApplication: 'https://api.powerplatform.com/PowerPages.Websites.Read',
        implicitFlow: false,
        multitenant: false
      },
      logger,
      verbose: false,
      debug: false
    });

    assert(postStub.notCalled);
    assert.strictEqual(actual.length, 1);
  });
});