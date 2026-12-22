import assert from 'assert';
import sinon from 'sinon';
import auth from '../../../../Auth.js';
import { cli } from '../../../../cli/cli.js';
import { getDefaultSettingValue } from '../../../../settingsNames.js';
import { CommandInfo } from '../../../../cli/CommandInfo.js';
import { Logger } from '../../../../cli/Logger.js';
import { CommandError } from '../../../../Command.js';
import request from '../../../../request.js';
import { telemetry } from '../../../../telemetry.js';
import { formatting } from '../../../../utils/formatting.js';
import { pid } from '../../../../utils/pid.js';
import { session } from '../../../../utils/session.js';
import { sinonUtil } from '../../../../utils/sinonUtil.js';
import commands from '../../commands.js';
import command, { options } from './bucket-add.js';

describe(commands.BUCKET_ADD, () => {
  const bucketAddResponse: any = {
    "@odata.context": "https://graph.microsoft.com/v1.0/$metadata#planner/buckets/$entity",
    "@odata.etag": "W/\"JzEtQnVja2V0QEBAQEBAQEBAQEBAQEBARCc=\"",
    "name": "Test",
    "planId": "iVPMIgdku0uFlou-KLNg6MkAE1O2",
    "orderHint": "8585768959120203639",
    "id": "pjd65fbVYU-CbrkG9fnQZMkAOnHH"
  };

  const groupByDisplayNameResponse: any = {
    "@odata.context": "https://graph.microsoft.com/v1.0/$metadata#groups",
    "value": [
      {
        "id": "0d0402ee-970f-4951-90b5-2f24519d2e40"
      }
    ]
  };

  const plansInOwnerGroup: any = {
    "@odata.context": "https://graph.microsoft.com/v1.0/$metadata#planner/plans",
    "@odata.count": 2,
    "value": [
      {
        "title": "My Planner Plan",
        "id": "iVPMIgdku0uFlou-KLNg6MkAE1O2"
      },
      {
        "title": "Sample Plan",
        "id": "uO1bj3fdekKuMitpeJqaj8kADBxO"
      }
    ]
  };

  const planResponse = {
    value: [
      {
        id: 'iVPMIgdku0uFlou-KLNg6MkAE1O2'
      }
    ]
  };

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
    auth.connection.accessTokens[(command as any).resource] = {
      accessToken: 'abc',
      expiresOn: new Date()
    };
    commandInfo = cli.getCommandInfo(command);
    commandOptionsSchema = commandInfo.command.getSchemaToParse() as typeof options;
  });

  beforeEach(() => {
    sinon.stub(request, 'post').callsFake(async (opts) => {
      if (opts.url === `https://graph.microsoft.com/v1.0/planner/buckets` &&
        JSON.stringify(opts.data) === JSON.stringify({
          "name": "My Planner Bucket",
          "planId": "iVPMIgdku0uFlou-KLNg6MkAE1O2"
        })) {
        return bucketAddResponse;
      }
      throw 'Invalid request';
    });
    sinon.stub(request, 'get').callsFake(async (opts) => {
      if (opts.url === `https://graph.microsoft.com/beta/planner/rosters/RuY-PSpdw02drevnYDTCJpgAEfoI/plans?$select=id`) {
        return planResponse;
      }
      if (opts.url === `https://graph.microsoft.com/v1.0/groups?$filter=displayName eq '${formatting.encodeQueryParameter('My Planner Group')}'&$select=id`) {
        return groupByDisplayNameResponse;
      }
      if (opts.url === `https://graph.microsoft.com/v1.0/groups/0d0402ee-970f-4951-90b5-2f24519d2e40/planner/plans?$select=id,title`) {
        return plansInOwnerGroup;
      }
      throw 'Invalid request';
    });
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
    (command as any).items = [];
    sinon.stub(cli, 'getSetting').callsFake(((settingName) => getDefaultSettingValue(settingName)));
  });

  afterEach(() => {
    sinonUtil.restore([
      request.get,
      request.post,
      cli.getSetting
    ]);
  });

  after(() => {
    sinon.restore();
    auth.connection.active = false;
    auth.connection.accessTokens = {};
  });

  it('has correct name', () => {
    assert.strictEqual(command.name, commands.BUCKET_ADD);
  });

  it('has a description', () => {
    assert.notStrictEqual(command.description, null);
  });

  it('passes validation when valid name and planId specified', () => {
    const actual = commandOptionsSchema.safeParse({
      name: 'My Planner Bucket',
      planId: 'iVPMIgdku0uFlou-KLNg6MkAE1O2'
    });
    assert.strictEqual(actual.success, true);
  });

  it('passes validation when valid name, planTitle, and ownerGroupId are specified', () => {
    const actual = commandOptionsSchema.safeParse({
      name: 'My Planner Bucket',
      planTitle: 'My Planner Plan',
      ownerGroupId: '0d0402ee-970f-4951-90b5-2f24519d2e40',
      orderHint: ' a!'
    });
    assert.strictEqual(actual.success, true);
  });

  it('passes validation when valid name, planTitle, and ownerGroupName are specified', () => {
    const actual = commandOptionsSchema.safeParse({
      name: 'My Planner Bucket',
      planTitle: 'My Planner Plan',
      ownerGroupName: 'My Planner Group',
      orderHint: ' a!'
    });
    assert.strictEqual(actual.success, true);
  });

  it('fails validation if the ownerGroupId is not a valid guid.', () => {
    const actual = commandOptionsSchema.safeParse({
      name: 'My Planner Bucket',
      planTitle: 'My Planner Plan',
      ownerGroupId: 'not-c49b-4fd4-8223-28f0ac3a6402'
    });
    assert.strictEqual(actual.success, false);
  });

  it('fails validation with unknown options', () => {
    const actual = commandOptionsSchema.safeParse({
      name: 'My Planner Bucket',
      planId: 'iVPMIgdku0uFlou-KLNg6MkAE1O2',
      unknownOption: 'value'
    });
    assert.strictEqual(actual.success, false);
  });

  it('correctly adds planner bucket with name and planId', async () => {
    await command.action(logger, {
      options: commandOptionsSchema.parse({
        name: 'My Planner Bucket',
        planId: 'iVPMIgdku0uFlou-KLNg6MkAE1O2'
      })
    });
    assert(loggerLogSpy.calledWith(bucketAddResponse));
  });

  it('correctly adds planner bucket with name, planTitle, and ownerGroupName', async () => {
    await command.action(logger, {
      options: commandOptionsSchema.parse({
        name: 'My Planner Bucket',
        planTitle: 'My Planner Plan',
        ownerGroupName: 'My Planner Group'
      })
    });
    assert(loggerLogSpy.calledWith(bucketAddResponse));
  });

  it('correctly adds planner bucket with name, planTitle, and ownerGroupId', async () => {
    await command.action(logger, {
      options: commandOptionsSchema.parse({
        name: 'My Planner Bucket',
        planTitle: 'My Planner Plan',
        ownerGroupId: '0d0402ee-970f-4951-90b5-2f24519d2e40',
        verbose: true
      })
    });
    assert(loggerLogSpy.calledWith(bucketAddResponse));
  });

  it('correctly adds planner bucket with name and rosterId', async () => {
    await command.action(logger, {
      options: commandOptionsSchema.parse({
        name: 'My Planner Bucket',
        rosterId: 'RuY-PSpdw02drevnYDTCJpgAEfoI',
        verbose: true
      })
    });
    assert(loggerLogSpy.calledWith(bucketAddResponse));
  });

  it('fails validation when ownerGroupName not found', async () => {
    sinonUtil.restore(request.get);
    sinon.stub(request, 'get').callsFake(async (opts) => {
      if ((opts.url as string).indexOf('/groups?$filter=displayName') > -1) {
        return { value: [] };
      }
      throw 'Invalid request';
    });

    await assert.rejects(command.action(logger, {
      options: {
        name: 'My Planner Bucket',
        planTitle: 'My Planner Plan',
        ownerGroupName: 'foo'
      }
    }), new CommandError(`The specified group 'foo' does not exist.`));
  });

  it('correctly handles API OData error', async () => {
    sinonUtil.restore(request.get);
    sinon.stub(request, 'get').rejects(new Error('An error has occurred.'));

    await assert.rejects(command.action(logger, { options: {} as any }), new CommandError('An error has occurred.'));
  });
});
