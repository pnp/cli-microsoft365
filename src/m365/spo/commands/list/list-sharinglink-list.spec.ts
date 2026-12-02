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
import { spo } from '../../../../utils/spo.js';
import { drive } from '../../../../utils/drive.js';
import { odata } from '../../../../utils/odata.js';
import commands from '../../commands.js';
import command, { options } from './list-sharinglink-list.js';

describe(commands.LIST_SHARINGLINK_LIST, () => {
  let log: any[];
  let logger: Logger;
  let loggerLogSpy: sinon.SinonSpy;
  let commandInfo: CommandInfo;
  let commandOptionsSchema: typeof options;

  const webUrl = 'https://contoso.sharepoint.com/sites/Marketing';
  const listId = '3ea5fe6a-5ecf-4c2c-a9db-8c48bdd2f4c3';
  const listTitle = 'Documents';
  const listUrl = '/sites/Marketing/Shared Documents';

  const rootFolderResponse = {
    RootFolder: { ServerRelativeUrl: '/sites/Marketing/Shared Documents' }
  };

  const driveResponse = {
    id: 'b!abc123',
    webUrl: 'https://contoso.sharepoint.com/sites/Marketing/Shared Documents'
  };

  const driveItemsResponse = [
    { id: 'item1', name: 'report.docx', webUrl: 'https://contoso.sharepoint.com/sites/Marketing/Shared%20Documents/report.docx', file: {} },
    { id: 'item2', name: 'budget.xlsx', webUrl: 'https://contoso.sharepoint.com/sites/Marketing/Shared%20Documents/budget.xlsx', file: {} },
    { id: 'root', name: 'Shared Documents', webUrl: 'https://contoso.sharepoint.com/sites/Marketing/Shared%20Documents' }
  ];

  const permissionsResponse = [
    {
      id: 'perm1',
      roles: ['read'],
      hasPassword: false,
      link: {
        scope: 'anonymous',
        type: 'view',
        webUrl: 'https://contoso.sharepoint.com/:w:/s/Marketing/abc'
      }
    }
  ];

  const editPermissionsResponse = [
    {
      id: 'perm2',
      roles: ['write'],
      hasPassword: false,
      link: {
        scope: 'organization',
        type: 'edit',
        webUrl: 'https://contoso.sharepoint.com/:w:/s/Marketing/def'
      }
    }
  ];

  before(() => {
    sinon.stub(auth, 'restoreAuth').resolves();
    sinon.stub(telemetry, 'trackEvent').resolves();
    sinon.stub(pid, 'getProcessName').returns('');
    sinon.stub(session, 'getId').returns('');
    auth.connection.active = true;
    commandInfo = cli.getCommandInfo(command);
    commandOptionsSchema = commandInfo.command.schema as typeof options;
  });

  beforeEach(() => {
    log = [];
    logger = {
      log: async (msg: string) => { log.push(msg); },
      logRaw: async (msg: string) => { log.push(msg); },
      logToStderr: async (msg: string) => { log.push(msg); }
    };
    loggerLogSpy = sinon.spy(logger, 'log');
  });

  afterEach(() => {
    sinonUtil.restore([request.get, spo.getSiteIdByMSGraph, drive.getDriveByUrl, odata.getAllItems]);
  });

  after(() => {
    sinon.restore();
    auth.connection.active = false;
  });

  it('has correct name', () => {
    assert.strictEqual(command.name, commands.LIST_SHARINGLINK_LIST);
  });

  it('has a description', () => {
    assert.notStrictEqual(command.description, null);
  });

  it('defines correct default properties', () => {
    assert.deepStrictEqual(command.defaultProperties(), ['itemName', 'path', 'scope', 'type', 'webUrl']);
  });

  it('fails validation if webUrl is not a valid SharePoint URL', () => {
    const actual = commandOptionsSchema.safeParse({ webUrl: 'invalid', listTitle });
    assert.strictEqual(actual.success, false);
  });

  it('fails validation if none of listId, listTitle, listUrl is provided', () => {
    // validated via getRefinedSchema; raw schema passes
    const refined = command.getRefinedSchema(commandOptionsSchema as any);
    const result = refined?.safeParse({ webUrl });
    assert.strictEqual(result?.success, false);
  });

  it('fails validation if scope has an invalid value', () => {
    const actual = commandOptionsSchema.safeParse({ webUrl, listTitle, scope: 'everyone' });
    assert.strictEqual(actual.success, false);
  });

  it('fails validation if linkType has an invalid value', () => {
    const actual = commandOptionsSchema.safeParse({ webUrl, listTitle, linkType: 'download' });
    assert.strictEqual(actual.success, false);
  });

  it('passes validation with listTitle', () => {
    const actual = commandOptionsSchema.safeParse({ webUrl, listTitle });
    assert.strictEqual(actual.success, true);
  });

  it('passes validation with listId', () => {
    const actual = commandOptionsSchema.safeParse({ webUrl, listId });
    assert.strictEqual(actual.success, true);
  });

  it('passes validation with listUrl', () => {
    const actual = commandOptionsSchema.safeParse({ webUrl, listUrl });
    assert.strictEqual(actual.success, true);
  });

  it('retrieves sharing links for a library specified by listTitle (JSON output)', async () => {
    sinon.stub(request, 'get').callsFake(async (opts) => {
      if (opts.url?.includes(`lists/getByTitle('${listTitle}')`)) {
        return rootFolderResponse;
      }
      throw 'Invalid request';
    });
    sinon.stub(spo, 'getSiteIdByMSGraph').resolves('site1');
    sinon.stub(drive, 'getDriveByUrl').resolves(driveResponse as any);
    sinon.stub(odata, 'getAllItems').callsFake(async (url: string) => {
      if (url.includes('/root/delta')) {
        return driveItemsResponse as any[];
      }
      return permissionsResponse as any[];
    });

    await command.action(logger, { options: { webUrl, listTitle, output: 'json' } });
    assert(loggerLogSpy.calledOnce);
    const result = loggerLogSpy.firstCall.args[0];
    // 2 file items × 1 permission each = 2 results
    assert.strictEqual(result.length, 2);
    assert.strictEqual(result[0].itemName, 'report.docx');
    assert.strictEqual(result[0].link.scope, 'anonymous');
  });

  it('retrieves sharing links for a library specified by listId', async () => {
    sinon.stub(request, 'get').callsFake(async (opts) => {
      if (opts.url?.includes(`lists('${listId}')`)) {
        return rootFolderResponse;
      }
      throw 'Invalid request';
    });
    sinon.stub(spo, 'getSiteIdByMSGraph').resolves('site1');
    sinon.stub(drive, 'getDriveByUrl').resolves(driveResponse as any);
    sinon.stub(odata, 'getAllItems').callsFake(async (url: string) => {
      if (url.includes('/root/delta')) return driveItemsResponse as any[];
      return permissionsResponse as any[];
    });

    await command.action(logger, { options: { webUrl, listId, output: 'json' } });
    assert(loggerLogSpy.calledOnce);
    const result = loggerLogSpy.firstCall.args[0];
    assert.strictEqual(result.length, 2);
  });

  it('retrieves sharing links for a library specified by listUrl', async () => {
    sinon.stub(request, 'get').callsFake(async (opts) => {
      if (opts.url?.includes('GetList(')) {
        return rootFolderResponse;
      }
      throw 'Invalid request';
    });
    sinon.stub(spo, 'getSiteIdByMSGraph').resolves('site1');
    sinon.stub(drive, 'getDriveByUrl').resolves(driveResponse as any);
    sinon.stub(odata, 'getAllItems').callsFake(async (url: string) => {
      if (url.includes('/root/delta')) return driveItemsResponse as any[];
      return permissionsResponse as any[];
    });

    await command.action(logger, { options: { webUrl, listUrl, output: 'json' } });
    assert(loggerLogSpy.calledOnce);
    const result = loggerLogSpy.firstCall.args[0];
    assert.strictEqual(result.length, 2);
  });

  it('filters by scope when --scope is provided', async () => {
    sinon.stub(request, 'get').resolves(rootFolderResponse);
    sinon.stub(spo, 'getSiteIdByMSGraph').resolves('site1');
    sinon.stub(drive, 'getDriveByUrl').resolves(driveResponse as any);

    let capturedPermUrl = '';
    sinon.stub(odata, 'getAllItems').callsFake(async (url: string) => {
      if (url.includes('/root/delta')) return driveItemsResponse as any[];
      capturedPermUrl = url;
      return permissionsResponse as any[];
    });

    await command.action(logger, { options: { webUrl, listTitle, scope: 'anonymous', output: 'json' } });
    assert(capturedPermUrl.includes(`Link/Scope eq 'anonymous'`));
  });

  it('filters by linkType client-side when --linkType is provided', async () => {
    sinon.stub(request, 'get').resolves(rootFolderResponse);
    sinon.stub(spo, 'getSiteIdByMSGraph').resolves('site1');
    sinon.stub(drive, 'getDriveByUrl').resolves(driveResponse as any);
    sinon.stub(odata, 'getAllItems').callsFake(async (url: string) => {
      if (url.includes('/root/delta')) return [driveItemsResponse[0]] as any[];
      return [...permissionsResponse, ...editPermissionsResponse] as any[];
    });

    await command.action(logger, { options: { webUrl, listTitle, linkType: 'edit', output: 'json' } });
    const result = loggerLogSpy.firstCall.args[0];
    // Only 'edit' type permission should remain
    assert.strictEqual(result.length, 1);
    assert.strictEqual(result[0].link.type, 'edit');
  });

  it('returns flattened output for text mode', async () => {
    sinon.stub(request, 'get').resolves(rootFolderResponse);
    sinon.stub(spo, 'getSiteIdByMSGraph').resolves('site1');
    sinon.stub(drive, 'getDriveByUrl').resolves(driveResponse as any);
    sinon.stub(odata, 'getAllItems').callsFake(async (url: string) => {
      if (url.includes('/root/delta')) return [driveItemsResponse[0]] as any[];
      return permissionsResponse as any[];
    });

    await command.action(logger, { options: { webUrl, listTitle, output: 'text' } });
    const result = loggerLogSpy.firstCall.args[0];
    assert.strictEqual(result[0].itemName, 'report.docx');
    assert.strictEqual(result[0].scope, 'anonymous');
    assert.strictEqual(result[0].type, 'view');
    assert.strictEqual(typeof result[0].link, 'undefined');
  });

  it('outputs verbose logging', async () => {
    sinon.stub(request, 'get').resolves(rootFolderResponse);
    sinon.stub(spo, 'getSiteIdByMSGraph').resolves('site1');
    sinon.stub(drive, 'getDriveByUrl').resolves(driveResponse as any);
    sinon.stub(odata, 'getAllItems').callsFake(async (url: string) => {
      if (url.includes('/root/delta')) return driveItemsResponse as any[];
      return permissionsResponse as any[];
    });
    const logToStderrSpy = sinon.spy(logger, 'logToStderr');

    await command.action(logger, { options: { webUrl, listTitle, verbose: true } });
    assert(logToStderrSpy.calledWith(sinon.match(/Retrieving sharing links/)));
  });

  it('handles error from API', async () => {
    sinon.stub(request, 'get').rejects({ error: { 'odata.error': { message: { value: 'An error has occurred' } } } });

    await assert.rejects(
      command.action(logger, { options: { webUrl, listTitle } }),
      (err: CommandError) => err.message === 'An error has occurred'
    );
  });
});
