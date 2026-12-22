import assert from 'assert';
import sinon from 'sinon';
import { telemetry } from '../../../../telemetry.js';
import auth from '../../../../Auth.js';
import { cli } from '../../../../cli/cli.js';
import { getDefaultSettingValue } from '../../../../settingsNames.js';
import { CommandInfo } from '../../../../cli/CommandInfo.js';
import { Logger } from '../../../../cli/Logger.js';
import { CommandError } from '../../../../Command.js';
import request from '../../../../request.js';
import { formatting } from '../../../../utils/formatting.js';
import { pid } from '../../../../utils/pid.js';
import { session } from '../../../../utils/session.js';
import { sinonUtil } from '../../../../utils/sinonUtil.js';
import { urlUtil } from '../../../../utils/urlUtil.js';
import commands from '../../commands.js';
import command, { options } from './listitem-attachment-get.js';

describe(commands.LISTITEM_ATTACHMENT_GET, () => {
  const webUrl = 'https://contoso.sharepoint.com/sites/project-x';
  const listId = '4fc5ba1e-18b7-49e0-81fe-54515cc2eede';
  const listTitle = 'Demo List';
  const listUrl = '/sites/project-x/Lists/DemoList';
  const listItemId = 147;
  const fileName = 'File1.jpg';
  const listServerRelativeUrl: string = urlUtil.getServerRelativePath(webUrl, listUrl);

  let log: any[];
  let logger: Logger;
  let loggerLogSpy: sinon.SinonSpy;
  let commandInfo: CommandInfo;
  let commandOptionsSchema: typeof options;

  const attachmentResponse = {
    "FileName": "File1.jpg",
    "FileNameAsPath": {
      "DecodedUrl": "File1.jpg"
    },
    "ServerRelativePath": {
      "DecodedUrl": "/sites/project-x/Lists/DemoListAttachments/147/File1.jpg"
    },
    "ServerRelativeUrl": "/sites/project-x/Lists/DemoListAttachments/147/File1.jpg"
  };

  const getFakes = async (opts: any): Promise<any> => {
    if ((opts.url as string).indexOf('/_api/web/lists') > -1) {
      return attachmentResponse;
    }

    if (opts.url === `https://contoso.sharepoint.com/sites/project-x/_api/web/GetList('${formatting.encodeQueryParameter(listServerRelativeUrl)}')/items(147)/AttachmentFiles('${fileName}')`) {
      return attachmentResponse;
    }

    throw 'Invalid request';
  };

  before(() => {
    sinon.stub(auth, 'restoreAuth').resolves();
    sinon.stub(telemetry, 'trackEvent').resolves();
    sinon.stub(pid, 'getProcessName').returns('');
    sinon.stub(session, 'getId').returns('');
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
    loggerLogSpy = sinon.spy(logger, 'log');
    sinon.stub(cli, 'getSetting').callsFake(((settingName) => getDefaultSettingValue(settingName)));
  });

  afterEach(() => {
    sinonUtil.restore([
      request.get,
      cli.getSetting
    ]);
  });

  after(() => {
    sinon.restore();
    auth.connection.active = false;
  });

  it('has correct name', () => {
    assert.strictEqual(command.name, commands.LISTITEM_ATTACHMENT_GET);
  });

  it('has a description', () => {
    assert.notStrictEqual(command.description, null);
  });

  it('fails validation if the webUrl option is not a valid SharePoint site URL', () => {
    const actual = commandOptionsSchema.safeParse({ webUrl: 'foo', listTitle: 'Demo List', listItemId: listItemId, fileName: fileName });
    assert.strictEqual(actual.success, false);
    assert.strictEqual(actual.error?.issues[0].message, `'foo' is not a valid SharePoint Online site URL.`);
  });

  it('passes validation if the webUrl option is a valid SharePoint site URL', () => {
    const actual = commandOptionsSchema.safeParse({ webUrl: 'https://contoso.sharepoint.com', listTitle: 'Demo List', listItemId: listItemId, fileName: fileName });
    assert.strictEqual(actual.success, true);
  });

  it('fails validation if the listId option is not a valid GUID', () => {
    const actual = commandOptionsSchema.safeParse({ webUrl: 'https://contoso.sharepoint.com', listId: 'foo', listItemId: listItemId, fileName: fileName });
    assert.strictEqual(actual.success, false);
    assert.strictEqual(actual.error?.issues[0].message, 'foo in option listId is not a valid GUID.');
  });

  it('passes validation if the listId option is a valid GUID', () => {
    const actual = commandOptionsSchema.safeParse({ webUrl: 'https://contoso.sharepoint.com', listId: listId, listItemId: listItemId, fileName: fileName });
    assert.strictEqual(actual.success, true);
  });

  it('fails validation if the specified listItemId is not a number', () => {
    const actual = commandOptionsSchema.safeParse({ webUrl: 'https://contoso.sharepoint.com', listTitle: 'Demo List', listItemId: 'a', fileName: fileName });
    assert.strictEqual(actual.success, false);
  });

  it('fails validation with unknown options', () => {
    const actual = commandOptionsSchema.safeParse({ webUrl: 'https://contoso.sharepoint.com', listTitle: 'Demo List', listItemId: listItemId, fileName: fileName, unknownOption: 'value' });
    assert.strictEqual(actual.success, false);
  });

  it('returns attachment from a list item by listId', async () => {
    sinon.stub(request, 'get').callsFake(getFakes);

    const options = {
      debug: true,
      webUrl: webUrl,
      listId: listId,
      listItemId: listItemId,
      fileName: fileName
    };

    await command.action(logger, { options: commandOptionsSchema.parse(options) });
    assert(loggerLogSpy.calledOnceWith(attachmentResponse));
  });

  it('returns attachment from a list item by listTitle', async () => {
    sinon.stub(request, 'get').callsFake(getFakes);

    const options = {
      debug: true,
      webUrl: webUrl,
      listTitle: listTitle,
      listItemId: listItemId,
      fileName: fileName
    };

    await command.action(logger, { options: commandOptionsSchema.parse(options) });
    assert(loggerLogSpy.calledOnceWith(attachmentResponse));
  });

  it('returns attachment from a list item by listUrl', async () => {
    sinon.stub(request, 'get').callsFake(getFakes);

    const options = {
      debug: true,
      webUrl: webUrl,
      listUrl: listUrl,
      listItemId: listItemId,
      fileName: fileName
    };

    await command.action(logger, { options: commandOptionsSchema.parse(options) });
    assert(loggerLogSpy.calledOnceWith(attachmentResponse));
  });

  it('correctly handles random API error', async () => {
    sinon.stub(request, 'get').rejects(new Error('An error has occurred'));

    const options = {
      webUrl: webUrl,
      listId: listId,
      listItemId: listItemId,
      fileName: fileName
    };

    await assert.rejects(command.action(logger, { options: commandOptionsSchema.parse(options) }), new CommandError('An error has occurred'));
  });

  it('correctly handles no attachment found', async () => {
    sinon.stub(request, 'get').rejects(new Error('Specified argument was out of the range of valid values.\r\nParameter name: fileName'));

    await assert.rejects(command.action(logger, {
      options: commandOptionsSchema.parse({
        webUrl: webUrl,
        listId: listId,
        listItemId: listItemId,
        fileName: fileName
      })
    }), new CommandError('Specified argument was out of the range of valid values.\r\nParameter name: fileName'));
  });
});