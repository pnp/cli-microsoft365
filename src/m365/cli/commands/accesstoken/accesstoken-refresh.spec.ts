import assert from 'assert';
import sinon from 'sinon';
import auth from '../../../../Auth.js';
import { cli } from '../../../../cli/cli.js';
import { CommandInfo } from '../../../../cli/CommandInfo.js';
import { Logger } from '../../../../cli/Logger.js';
import { CommandError } from '../../../../Command.js';
import { telemetry } from '../../../../telemetry.js';
import { pid } from '../../../../utils/pid.js';
import { session } from '../../../../utils/session.js';
import { sinonUtil } from '../../../../utils/sinonUtil.js';
import commands from '../../commands.js';
import command, { options } from './accesstoken-refresh.js';

describe(commands.ACCESSTOKEN_REFRESH, () => {
  let log: any[];
  let logger: Logger;
  let commandInfo: CommandInfo;
  let commandOptionsSchema: typeof options;
  let previousAccessTokens: typeof auth.connection.accessTokens;
  let previousSpoUrl: typeof auth.connection.spoUrl;

  before(() => {
    sinon.stub(auth, 'restoreAuth').resolves();
    sinon.stub(telemetry, 'trackEvent').resolves();
    sinon.stub(pid, 'getProcessName').returns('');
    sinon.stub(session, 'getId').returns('');
    previousAccessTokens = { ...auth.connection.accessTokens };
    previousSpoUrl = auth.connection.spoUrl;
    auth.connection.accessTokens = {};
    auth.connection.spoUrl = undefined;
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
  });

  afterEach(() => {
    sinonUtil.restore([
      auth.ensureAccessToken
    ]);
    auth.connection.accessTokens = {};
    auth.connection.spoUrl = undefined;
  });

  after(() => {
    sinon.restore();
    auth.connection.active = false;
    auth.connection.accessTokens = previousAccessTokens;
    auth.connection.spoUrl = previousSpoUrl;
  });

  it('has correct name', () => {
    assert.strictEqual(command.name, commands.ACCESSTOKEN_REFRESH);
  });

  it('has a description', () => {
    assert.notStrictEqual(command.description, null);
  });

  it('passes validation with no options', () => {
    const actual = commandOptionsSchema.safeParse({});
    assert.strictEqual(actual.success, true);
  });

  it('passes validation with resource option', () => {
    const actual = commandOptionsSchema.safeParse({ resource: 'https://graph.microsoft.com' });
    assert.strictEqual(actual.success, true);
  });

  it('fails validation with unknown options', () => {
    const actual = commandOptionsSchema.safeParse({
      unknownOption: 'value'
    });
    assert.strictEqual(actual.success, false);
  });

  it('refreshes all cached access tokens', async () => {
    const d: Date = new Date();
    d.setMinutes(d.getMinutes() + 1);
    auth.connection.accessTokens['https://graph.microsoft.com'] = {
      expiresOn: d.toString(),
      accessToken: 'ABC'
    };
    auth.connection.accessTokens['https://contoso.sharepoint.com'] = {
      expiresOn: d.toString(),
      accessToken: 'DEF'
    };

    const ensureAccessTokenStub = sinon.stub(auth, 'ensureAccessToken').resolves('NEW_TOKEN');

    await command.action(logger, { options: commandOptionsSchema.parse({ verbose: true }) });
    assert.strictEqual(ensureAccessTokenStub.callCount, 2);
    assert(ensureAccessTokenStub.calledWithExactly('https://graph.microsoft.com', logger, false, true));
    assert(ensureAccessTokenStub.calledWithExactly('https://contoso.sharepoint.com', logger, false, true));
  });

  it('does not request new tokens when no cached access tokens exist (verbose)', async () => {
    const ensureAccessTokenStub = sinon.stub(auth, 'ensureAccessToken').resolves('NEW_TOKEN');

    await command.action(logger, { options: commandOptionsSchema.parse({ verbose: true }) });
    assert(ensureAccessTokenStub.notCalled);
    assert(log.includes('No cached access tokens found.'));
  });

  it('does not request new tokens when no cached access tokens exist', async () => {
    const ensureAccessTokenStub = sinon.stub(auth, 'ensureAccessToken').resolves('NEW_TOKEN');

    await command.action(logger, { options: commandOptionsSchema.parse({}) });
    assert(ensureAccessTokenStub.notCalled);
    assert.strictEqual(log.length, 0);
  });

  it('refreshes access token for the specified resource', async () => {
    const ensureAccessTokenStub = sinon.stub(auth, 'ensureAccessToken').resolves('NEW_TOKEN');

    await command.action(logger, { options: commandOptionsSchema.parse({ resource: 'https://graph.microsoft.com' }) });
    assert.strictEqual(ensureAccessTokenStub.callCount, 1);
    assert(ensureAccessTokenStub.calledWithExactly('https://graph.microsoft.com', logger, false, true));
  });

  it('refreshes access token for SharePoint when sharepoint specified as the resource and SPO URL previously retrieved', async () => {
    auth.connection.spoUrl = 'https://contoso.sharepoint.com';
    const ensureAccessTokenStub = sinon.stub(auth, 'ensureAccessToken').resolves('NEW_TOKEN');

    await command.action(logger, { options: commandOptionsSchema.parse({ resource: 'sharepoint' }) });
    assert.strictEqual(ensureAccessTokenStub.callCount, 1);
    assert(ensureAccessTokenStub.calledWithExactly('https://contoso.sharepoint.com', logger, false, true));
  });

  it('returns error when sharepoint specified as resource and SPO URL not available', async () => {
    await assert.rejects(
      command.action(logger, { options: commandOptionsSchema.parse({ resource: 'sharepoint' }) }),
      new CommandError(`SharePoint URL undefined. Use the 'm365 spo set --url https://contoso.sharepoint.com' command to set the URL`)
    );
  });

  it('refreshes access token for graph.microsoft.com when graph specified as the resource', async () => {
    const ensureAccessTokenStub = sinon.stub(auth, 'ensureAccessToken').resolves('NEW_TOKEN');

    await command.action(logger, { options: commandOptionsSchema.parse({ resource: 'graph' }) });
    assert.strictEqual(ensureAccessTokenStub.callCount, 1);
    assert(ensureAccessTokenStub.calledWithExactly('https://graph.microsoft.com', logger, false, true));
  });

  it('correctly handles error when refreshing access token', async () => {
    sinon.stub(auth, 'ensureAccessToken').rejects(new Error('An error has occurred'));

    await assert.rejects(
      command.action(logger, { options: commandOptionsSchema.parse({ resource: 'https://graph.microsoft.com' }) }),
      new CommandError('An error has occurred')
    );
  });
});
