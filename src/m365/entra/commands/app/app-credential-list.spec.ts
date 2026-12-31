import assert from 'assert';
import sinon from 'sinon';
import auth from '../../../../Auth.js';
import { CommandError } from '../../../../Command.js';
import { cli } from '../../../../cli/cli.js';
import { CommandInfo } from '../../../../cli/CommandInfo.js';
import { Logger } from '../../../../cli/Logger.js';
import request from '../../../../request.js';
import { telemetry } from '../../../../telemetry.js';
import { entraApp } from '../../../../utils/entraApp.js';
import { pid } from '../../../../utils/pid.js';
import { session } from '../../../../utils/session.js';
import { sinonUtil } from '../../../../utils/sinonUtil.js';
import commands from '../../commands.js';
import command, { options } from './app-credential-list.js';

describe(commands.APP_CREDENTIAL_LIST, () => {
  const appId = '2bf26ae1-9be3-425f-a393-5fe8390e3a36';
  const appName = 'My App';
  const appObjectId = '29807f3b-fef6-4985-b987-8c2565d021bc';

  //#region Mocked Responses
  const applicationWithCredentials = {
    passwordCredentials: [
      {
        keyId: '0f2f2b9d-4b6e-4b2a-8e1a-111111111111',
        displayName: 'CI/CD secret',
        startDateTime: '2026-01-01T00:00:00Z',
        endDateTime: '2027-01-01T00:00:00Z',
        hint: 'abc'
      }
    ],
    keyCredentials: [
      {
        keyId: '1a3c5e7f-9b2d-4f6a-8c0e-222222222222',
        displayName: 'CN=Contoso',
        startDateTime: '2026-02-01T00:00:00Z',
        endDateTime: '2027-02-01T00:00:00Z',
        customKeyIdentifier: 'A1B2C3D4E5=='
      }
    ]
  };

  const expectedCredentials = [
    {
      keyId: '0f2f2b9d-4b6e-4b2a-8e1a-111111111111',
      type: 'Secret',
      displayName: 'CI/CD secret',
      startDateTime: '2026-01-01T00:00:00Z',
      endDateTime: '2027-01-01T00:00:00Z',
      hint: 'abc'
    },
    {
      keyId: '1a3c5e7f-9b2d-4f6a-8c0e-222222222222',
      type: 'Certificate',
      displayName: 'CN=Contoso',
      startDateTime: '2026-02-01T00:00:00Z',
      endDateTime: '2027-02-01T00:00:00Z',
      thumbprint: 'A1B2C3D4E5=='
    }
  ];

  const applicationWithoutCredentials = {};

  const applicationWithNullCredentialFields = {
    passwordCredentials: [
      {
        keyId: null,
        displayName: null,
        startDateTime: null,
        endDateTime: null,
        hint: null
      }
    ],
    keyCredentials: [
      {
        keyId: null,
        displayName: null,
        startDateTime: null,
        endDateTime: null,
        customKeyIdentifier: null
      }
    ]
  };

  const expectedNullCredentials = [
    {
      keyId: undefined,
      type: 'Secret',
      displayName: undefined,
      startDateTime: undefined,
      endDateTime: undefined,
      hint: undefined
    },
    {
      keyId: undefined,
      type: 'Certificate',
      displayName: undefined,
      startDateTime: undefined,
      endDateTime: undefined,
      thumbprint: undefined
    }
  ];
  //#endregion

  let log: string[];
  let logger: Logger;
  let loggerLogSpy: sinon.SinonSpy;
  let commandInfo: CommandInfo;
  let commandOptionsSchema: typeof options;

  before(() => {
    sinon.stub(auth, 'restoreAuth').resolves();
    sinon.stub(telemetry, 'trackEvent').resolves();
    sinon.stub(pid, 'getProcessName').returns('');
    sinon.stub(session, 'getId').returns('');
    auth.connection.active = true;
    commandInfo = cli.getCommandInfo(command);
    commandOptionsSchema = commandInfo.command.getSchemaToParse() as typeof options;
    sinon.stub(cli, 'getSettingWithDefaultValue').callsFake((settingName: string, defaultValue: any) => {
      if (settingName === 'prompt') {
        return false;
      }

      return defaultValue;
    });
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
    loggerLogSpy = sinon.spy(logger, 'log');
  });

  afterEach(() => {
    sinonUtil.restore([
      request.get,
      cli.getSettingWithDefaultValue,
      entraApp.getAppRegistrationByAppId,
      entraApp.getAppRegistrationByAppName,
      entraApp.getAppRegistrationByObjectId
    ]);
  });

  after(() => {
    sinon.restore();
    auth.connection.active = false;
  });

  it('has correct name', () => {
    assert.strictEqual(command.name, commands.APP_CREDENTIAL_LIST);
  });

  it('has a description', () => {
    assert.notStrictEqual(command.description, null);
  });

  it('defines correct properties for the default output', () => {
    assert.deepStrictEqual(command.defaultProperties(), ['keyId', 'type', 'displayName', 'startDateTime', 'endDateTime']);
  });

  it('fails validation if the appId is not a valid GUID', () => {
    const actual = commandOptionsSchema.safeParse({ appId: '123' });
    assert.strictEqual(actual.success, false);
  });

  it('passes validation if the appId is a valid GUID', () => {
    const actual = commandOptionsSchema.safeParse({ appId: appId });
    assert.strictEqual(actual.success, true);
  });

  it('fails validation if the appObjectId is not a valid GUID', () => {
    const actual = commandOptionsSchema.safeParse({ appObjectId: '123' });
    assert.strictEqual(actual.success, false);
  });

  it('passes validation if the appObjectId is a valid GUID', () => {
    const actual = commandOptionsSchema.safeParse({ appObjectId: appObjectId });
    assert.strictEqual(actual.success, true);
  });

  it('passes validation if the appName is specified', () => {
    const actual = commandOptionsSchema.safeParse({ appName: appName });
    assert.strictEqual(actual.success, true);
  });

  it('fails validation if neither the appId, appName, nor appObjectId are provided', () => {
    const actual = commandOptionsSchema.safeParse({});
    assert.strictEqual(actual.success, false);
  });

  it('fails validation when appId, appName, and appObjectId are specified', () => {
    const actual = commandOptionsSchema.safeParse({
      appId: appId,
      appName: appName,
      appObjectId: appObjectId
    });
    assert.strictEqual(actual.success, false);
  });

  it('fails validation with unknown options', () => {
    const actual = commandOptionsSchema.safeParse({ appId: appId, unknownOption: 'value' });
    assert.strictEqual(actual.success, false);
  });

  it('lists the credentials of an app registration when using appObjectId', async () => {
    const getStub = sinon.stub(entraApp, 'getAppRegistrationByObjectId').resolves(applicationWithCredentials);

    await command.action(logger, { options: { appObjectId: appObjectId, verbose: true } });
    assert(getStub.calledOnceWith(appObjectId, ['passwordCredentials', 'keyCredentials']));
    assert(loggerLogSpy.calledOnceWith(expectedCredentials));
  });

  it('lists the credentials of an app registration when using appId', async () => {
    const getStub = sinon.stub(entraApp, 'getAppRegistrationByAppId').resolves(applicationWithCredentials);

    await command.action(logger, { options: { appId: appId, verbose: true } });
    assert(getStub.calledOnceWith(appId, ['passwordCredentials', 'keyCredentials']));
    assert(loggerLogSpy.calledOnceWith(expectedCredentials));
  });

  it('lists the credentials of an app registration when using appName', async () => {
    const getStub = sinon.stub(entraApp, 'getAppRegistrationByAppName').resolves(applicationWithCredentials);

    await command.action(logger, { options: { appName: appName, verbose: true } });
    assert(getStub.calledOnceWith(appName, ['passwordCredentials', 'keyCredentials']));
    assert(loggerLogSpy.calledOnceWith(expectedCredentials));
  });

  it('maps missing credential metadata fields to undefined', async () => {
    sinon.stub(entraApp, 'getAppRegistrationByObjectId').resolves(applicationWithNullCredentialFields);

    await command.action(logger, { options: { appObjectId: appObjectId } });
    assert(loggerLogSpy.calledOnceWith(expectedNullCredentials));
  });

  it('returns an empty array when the app registration has no credentials', async () => {
    sinon.stub(entraApp, 'getAppRegistrationByObjectId').resolves(applicationWithoutCredentials);

    await command.action(logger, { options: { appObjectId: appObjectId } });
    assert(loggerLogSpy.calledOnceWith([]));
  });

  it('correctly handles API error', async () => {
    sinon.stub(entraApp, 'getAppRegistrationByObjectId').rejects({
      error: {
        error: {
          code: 'Request_ResourceNotFound',
          message: `App with objectId '${appObjectId}' not found in Microsoft Entra ID.`
        }
      }
    });

    await assert.rejects(command.action(logger, { options: { appObjectId: appObjectId } }),
      new CommandError(`App with objectId '${appObjectId}' not found in Microsoft Entra ID.`));
  });
});
