import assert from 'assert';
import sinon from 'sinon';
import auth from '../../../../Auth.js';
import { cli } from '../../../../cli/cli.js';
import { CommandInfo } from '../../../../cli/CommandInfo.js';
import { Logger } from '../../../../cli/Logger.js';
import { CommandError } from '../../../../Command.js';
import request from '../../../../request.js';
import { telemetry } from '../../../../telemetry.js';
import { pid } from '../../../../utils/pid.js';
import { session } from '../../../../utils/session.js';
import { sinonUtil } from '../../../../utils/sinonUtil.js';
import commands from '../../commands.js';
import command, { options } from './managedapp-list.js';
import { accessToken } from '../../../../utils/accessToken.js';

describe(commands.MANAGEDAPP_LIST, () => {
  let log: string[];
  let logger: Logger;
  let commandInfo: CommandInfo;
  let commandOptionsSchema: typeof options;

  before(() => {
    sinon.stub(auth, 'restoreAuth').resolves();
    sinon.stub(telemetry, 'trackEvent').resolves();
    sinon.stub(pid, 'getProcessName').returns('');
    sinon.stub(session, 'getId').returns('');
    sinon.stub(accessToken, 'assertAccessTokenType').returns();
    auth.connection.active = true;
    commandInfo = cli.getCommandInfo(command);
    commandOptionsSchema = commandInfo.command.getSchemaToParse() as typeof options;
  });

  const tenantId = '11111111-2222-3333-4444-555555555566';
  const tenantUrl = 'https://il-111111112222333344445555555555.66.tenant.api.powerplatform.com/managedapps/apps?api-version=1';
  const environmentName = 'Default-d87a7535-dd31-4437-bfe1-95340acd55c5';
  const environmentUrl = 'https://defaultd87a7535dd314437bfe195340acd55.c5.environment.api.powerplatform.com/managedapps/apps?api-version=1';

  const playQuery = '&permission=Repositories.MicrosoftApps.Play.Read';
  const editQuery = '&permission=Repositories.Repositories.Write';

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
    auth.connection.identityTenantId = tenantId;
  });

  afterEach(() => {
    sinonUtil.restore([
      request.get
    ]);
    auth.connection.identityTenantId = undefined;
  });

  after(() => {
    sinon.restore();
    auth.connection.active = false;
  });

  it('has correct name', () => {
    assert.strictEqual(command.name, commands.MANAGEDAPP_LIST);
  });

  it('has a description', () => {
    assert.notStrictEqual(command.description, null);
  });

  it('has default properties', () => {
    assert.deepStrictEqual(command.defaultProperties(), ['id', 'name', 'displayName', 'lastDeployedTime']);
  });

  it('passes validation without options', () => {
    assert.strictEqual(commandOptionsSchema.safeParse({}).success, true);
  });

  it('fails validation with an invalid permission', () => {
    assert.strictEqual(commandOptionsSchema.safeParse({ permission: 'write' }).success, false);
  });

  it('fails validation with an empty environment name', () => {
    assert.strictEqual(commandOptionsSchema.safeParse({ environmentName: '' }).success, false);
  });

  it('fails validation with unknown options', () => {
    assert.strictEqual(commandOptionsSchema.safeParse({ unknownOption: 'value' }).success, false);
  });

  it('lists tenant-wide managed apps for both permissions when none is specified', async () => {
    sinon.stub(request, 'get').callsFake(async (opts) => {
      if (opts.url === `${tenantUrl}${playQuery}`) {
        return { value: [{ id: '1' }, { id: '2' }] };
      }
      if (opts.url === `${tenantUrl}${editQuery}`) {
        return { value: [{ id: '3' }] };
      }
      throw 'Invalid request';
    });

    await command.action(logger, { options: commandOptionsSchema.parse({ verbose: true }) });

    assert.deepStrictEqual(log[log.length - 1], [{ id: '3' }, { id: '1' }, { id: '2' }]);
  });

  it('removes duplicates when an app is returned for both permissions', async () => {
    sinon.stub(request, 'get').callsFake(async (opts) => {
      if (opts.url === `${environmentUrl}${playQuery}`) {
        return { value: [{ id: '1' }, { id: '2' }] };
      }
      if (opts.url === `${environmentUrl}${editQuery}`) {
        return { value: [{ id: '2' }, { id: '3' }] };
      }
      throw 'Invalid request';
    });

    await command.action(logger, { options: commandOptionsSchema.parse({ environmentName: environmentName }) });

    assert.deepStrictEqual(log[log.length - 1], [{ id: '2' }, { id: '3' }, { id: '1' }]);
  });

  it('keeps items without an id', async () => {
    sinon.stub(request, 'get').resolves({ value: [{ name: 'a' }, { name: 'b' }] });

    await command.action(logger, { options: commandOptionsSchema.parse({ permission: 'play' }) });

    assert.deepStrictEqual(log[log.length - 1], [{ name: 'a' }, { name: 'b' }]);
  });

  it('lists managed apps in an environment with the edit permission', async () => {
    sinon.stub(request, 'get').callsFake(async (opts) => {
      if (opts.url === `${environmentUrl}${editQuery}`) {
        return { value: [{ id: '1' }] };
      }
      throw 'Invalid request';
    });

    await command.action(logger, { options: commandOptionsSchema.parse({ environmentName: environmentName, permission: 'edit' }) });

    assert.deepStrictEqual(log[log.length - 1], [{ id: '1' }]);
  });

  it('lists managed apps with the play permission', async () => {
    sinon.stub(request, 'get').callsFake(async (opts) => {
      if (opts.url === `${tenantUrl}${playQuery}`) {
        return { value: [{ id: '1' }] };
      }
      throw 'Invalid request';
    });

    await command.action(logger, { options: commandOptionsSchema.parse({ permission: 'play' }) });

    assert.deepStrictEqual(log[log.length - 1], [{ id: '1' }]);
  });

  it('follows the next link until all pages are retrieved', async () => {
    const nextLink = `${environmentUrl}${playQuery}&$skiptoken=abc`;
    sinon.stub(request, 'get').callsFake(async (opts) => {
      if (opts.url === `${environmentUrl}${playQuery}`) {
        return { value: [{ id: '1' }], nextLink: nextLink };
      }
      if (opts.url === nextLink) {
        return { value: [{ id: '2' }] };
      }
      throw 'Invalid request';
    });

    await command.action(logger, { options: commandOptionsSchema.parse({ environmentName: environmentName, permission: 'play', verbose: true }) });

    assert.deepStrictEqual(log[log.length - 1], [{ id: '1' }, { id: '2' }]);
  });

  it('follows a relative next link and keeps the permission filter when the link omits it', async () => {
    sinon.stub(request, 'get').callsFake(async (opts) => {
      if (opts.url === `${environmentUrl}${playQuery}`) {
        return { value: [{ id: '1' }], nextLink: '/managedapps/apps?api-version=1&$skiptoken=abc' };
      }
      if (opts.url === `${environmentUrl}&$skiptoken=abc${playQuery}`) {
        return { value: [{ id: '2' }] };
      }
      throw 'Invalid request';
    });

    await command.action(logger, { options: commandOptionsSchema.parse({ environmentName: environmentName, permission: 'play' }) });

    assert.deepStrictEqual(log[log.length - 1], [{ id: '1' }, { id: '2' }]);
  });

  it('adds the permission filter to a next link without a query string', async () => {
    sinon.stub(request, 'get').callsFake(async (opts) => {
      if (opts.url === `${environmentUrl}${editQuery}`) {
        return { value: [{ id: '1' }], nextLink: '/managedapps/apps/next' };
      }
      if (opts.url === 'https://defaultd87a7535dd314437bfe195340acd55.c5.environment.api.powerplatform.com/managedapps/apps/next?permission=Repositories.Repositories.Write') {
        return { value: [{ id: '2' }] };
      }
      throw 'Invalid request';
    });

    await command.action(logger, { options: commandOptionsSchema.parse({ environmentName: environmentName, permission: 'edit' }) });

    assert.deepStrictEqual(log[log.length - 1], [{ id: '1' }, { id: '2' }]);
  });

  it('fails when more than 200 pages are available', async () => {
    let counter = 0;
    const getStub = sinon.stub(request, 'get').callsFake(async () => ({ value: [{ id: String(counter++) }], nextLink: `${environmentUrl}${playQuery}` }));

    await assert.rejects(command.action(logger, { options: commandOptionsSchema.parse({ environmentName: environmentName, permission: 'play' }) }),
      new CommandError('Retrieving managed apps stopped after 200 pages while more results are available. The list is incomplete.'));

    assert.strictEqual(getStub.callCount, 200);
    assert.strictEqual(log.length, 0);
  });

  it('refuses to follow a next link to a foreign host', async () => {
    sinon.stub(request, 'get').resolves({ value: [], nextLink: 'https://evil.example.com/managedapps/apps' });

    await assert.rejects(command.action(logger, { options: commandOptionsSchema.parse({ environmentName: environmentName }) }),
      new CommandError(`Refusing to follow the next link to 'https://evil.example.com'.`));
  });

  it('fails when the tenant id is unknown', async () => {
    auth.connection.identityTenantId = undefined;

    await assert.rejects(command.action(logger, { options: commandOptionsSchema.parse({}) }),
      new CommandError('Could not determine the tenant id from the current connection. Log in again and retry.'));
  });

  it('fails with an invalid environment name', async () => {
    await assert.rejects(command.action(logger, { options: commandOptionsSchema.parse({ environmentName: 'evil.com/x' }) }),
      new CommandError(`'evil.com/x' is not a valid environment id.`));
  });

  it('handles error correctly', async () => {
    sinon.stub(request, 'get').rejects({ error: { error: { message: 'An error has occurred' } } });

    await assert.rejects(command.action(logger, { options: commandOptionsSchema.parse({}) }), new CommandError('An error has occurred'));
  });
});
