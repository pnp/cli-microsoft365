import assert from 'assert';
import sinon from 'sinon';
import { entraServicePrincipal } from './entraServicePrincipal.js';
import { cli } from '../cli/cli.js';
import request from '../request.js';
import { sinonUtil } from './sinonUtil.js';
import { formatting } from './formatting.js';
import { getDefaultSettingValue, settingsNames } from '../settingsNames.js';
import { ServicePrincipal } from '@microsoft/microsoft-graph-types';

describe('utils/entraServicePrincipal', () => {
  const servicePrincipalId = 'fc33aa61-cf0e-46b6-9506-f633347202ab';
  const appId = '7f5df2f4-9ed6-4df7-86d7-eefbfc4ab091';
  const appName = 'ContosoApp';
  const secondServicePrincipalId = 'fc33aa61-cf0e-1234-9506-f633347202ac';
  const servicePrincipal: ServicePrincipal = {
    id: servicePrincipalId,
    appId: appId,
    displayName: appName
  };

  afterEach(() => {
    sinonUtil.restore([
      request.get,
      request.post,
      cli.getSetting,
      cli.handleMultipleResultsFound
    ]);
  });

  it('correctly get single service principal id by appId using getServicePrincipalFromAppId', async () => {
    sinon.stub(request, 'get').callsFake(async opts => {
      if (opts.url === `https://graph.microsoft.com/v1.0/servicePrincipals?$filter=appId eq '${appId}'`) {
        return {
          value: [
            {
              id: servicePrincipalId
            }
          ]
        };
      }

      return 'Invalid Request';
    });

    const actual = await entraServicePrincipal.getServicePrincipalByAppId(appId);
    assert.deepStrictEqual(actual.id, servicePrincipalId);
  });

  it('correctly get single service principal id by appId using getServicePrincipalFromAppName', async () => {
    sinon.stub(request, 'get').callsFake(async opts => {
      if (opts.url === `https://graph.microsoft.com/v1.0/servicePrincipals?$filter=displayName eq '${formatting.encodeQueryParameter(appName)}'`) {
        return {
          value: [
            {
              id: servicePrincipalId
            }
          ]
        };
      }

      return 'Invalid Request';
    });

    const actual = await entraServicePrincipal.getServicePrincipalByAppName(appName);
    assert.deepStrictEqual(actual.id, servicePrincipalId);
  });

  it('handles selecting single service principal when multiple servicePrincipals with the specified name found using getServicePrincipalFromAppName and cli is set to prompt', async () => {
    sinon.stub(request, 'get').callsFake(async opts => {
      if (opts.url === `https://graph.microsoft.com/v1.0/servicePrincipals?$filter=displayName eq '${formatting.encodeQueryParameter(appName)}'&$select=id`) {
        return {
          value: [
            { id: servicePrincipalId },
            { id: secondServicePrincipalId }
          ]
        };
      }

      return 'Invalid Request';
    });

    sinon.stub(cli, 'handleMultipleResultsFound').resolves({ id: secondServicePrincipalId });

    const actual = await entraServicePrincipal.getServicePrincipalByAppName(appName, 'id');
    assert.deepStrictEqual(actual.id, secondServicePrincipalId);
  });

  it('throws error message when no service principal was found using getServicePrincipalFromAppId', async () => {
    sinon.stub(request, 'get').callsFake(async (opts) => {
      if (opts.url === `https://graph.microsoft.com/v1.0/servicePrincipals?$filter=appId eq '${appId}'&$select=id`) {
        return { value: [] };
      }

      throw 'Invalid Request';
    });

    await assert.rejects(entraServicePrincipal.getServicePrincipalByAppId(appId, 'id'),
      new Error(`Service principal with appId '${appId}' not found in Microsoft Entra ID.`));
  });

  it('throws error message when no service principal was found using getServicePrincipalFromAppName', async () => {
    sinon.stub(request, 'get').callsFake(async (opts) => {
      if (opts.url === `https://graph.microsoft.com/v1.0/servicePrincipals?$filter=displayName eq '${formatting.encodeQueryParameter(appName)}'`) {
        return { value: [] };
      }

      throw 'Invalid Request';
    });

    await assert.rejects(entraServicePrincipal.getServicePrincipalByAppName(appName),
      new Error(`Service principal with name '${appName}' not found in Microsoft Entra ID.`));
  });

  it('throws error message when multiple service principals were found using getServicePrincipalFromAppName', async () => {
    sinon.stub(cli, 'getSetting').callsFake((settingName) => {
      if (settingName === settingsNames.prompt) {
        return false;
      }

      return getDefaultSettingValue(settingName);
    });

    sinon.stub(request, 'get').callsFake(async opts => {
      if (opts.url === `https://graph.microsoft.com/v1.0/servicePrincipals?$filter=displayName eq '${formatting.encodeQueryParameter(appName)}'`) {
        return {
          value: [
            { id: servicePrincipalId },
            { id: secondServicePrincipalId }
          ]
        };
      }

      return 'Invalid Request';
    });

    await assert.rejects(entraServicePrincipal.getServicePrincipalByAppName(appName),
      new Error(`Multiple service principals with name '${appName}' found in Microsoft Entra ID. Found: ${servicePrincipalId}, ${secondServicePrincipalId}.`));
  });

  it('correctly get all service principals using getServicePrincipals', async () => {
    const allServicePrincipals = [
      { id: servicePrincipalId, displayName: 'Principal 1' },
      { id: secondServicePrincipalId, displayName: 'Principal 2' }
    ];

    sinon.stub(request, 'get').callsFake(async (opts) => {
      if (opts.url === `https://graph.microsoft.com/v1.0/servicePrincipals`) {
        return {
          value: allServicePrincipals
        };
      }

      throw 'Invalid Request';
    });

    const actual = await entraServicePrincipal.getServicePrincipals();
    assert.deepStrictEqual(actual, allServicePrincipals);
  });

  it('correctly get all service principals with options using getServicePrincipals', async () => {
    const allServicePrincipals = [
      { id: servicePrincipalId },
      { id: secondServicePrincipalId }
    ];

    sinon.stub(request, 'get').callsFake(async (opts) => {
      if (opts.url === `https://graph.microsoft.com/v1.0/servicePrincipals?$select=id`) {
        return {
          value: allServicePrincipals
        };
      }

      throw 'Invalid Request';
    });

    const actual = await entraServicePrincipal.getServicePrincipals('id');
    assert.deepStrictEqual(actual, allServicePrincipals);
  });

  it('correctly creates a service principal for an app specified by application id', async () => {
    sinon.stub(request, 'post').callsFake(async (opts) => {
      if (opts.url === `https://graph.microsoft.com/v1.0/servicePrincipals`) {
        return servicePrincipal;
      }

      throw 'Invalid Request';
    });

    const actual = await entraServicePrincipal.createServicePrincipal(appId);
    assert.deepStrictEqual(actual, servicePrincipal);
  });
});