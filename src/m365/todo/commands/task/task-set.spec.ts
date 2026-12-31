import assert from 'assert';
import sinon from 'sinon';
import auth from '../../../../Auth.js';
import { cli } from '../../../../cli/cli.js';
import { CommandInfo } from '../../../../cli/CommandInfo.js';
import { Logger } from '../../../../cli/Logger.js';
import { CommandError } from '../../../../Command.js';
import request, { CliRequestOptions } from '../../../../request.js';
import { telemetry } from '../../../../telemetry.js';
import { pid } from '../../../../utils/pid.js';
import { session } from '../../../../utils/session.js';
import { sinonUtil } from '../../../../utils/sinonUtil.js';
import commands from '../../commands.js';
import command, { options } from './task-set.js';
import { getDefaultSettingValue, settingsNames } from '../../../../settingsNames.js';
import { accessToken } from '../../../../utils/accessToken.js';

describe(commands.TASK_SET, () => {
  let log: string[];
  let logger: Logger;
  let commandInfo: CommandInfo;
  let commandOptionsSchema: typeof options;
  let patchStub: sinon.SinonStub<[options: CliRequestOptions]>;
  let loggerLogSpy: sinon.SinonSpy;

  const getRequestData = {
    "@odata.context": "https://graph.microsoft.com/v1.0/$metadata#users('4cb2b035-ad76-406c-bdc4-6c72ad403a22')/todo/lists",
    "value": [
      {
        "@odata.etag": "W/\"hHKQZHItDEOVCn8U3xuA2AABoWDAng==\"",
        "displayName": "Tasks List",
        "isOwner": true,
        "isShared": false,
        "wellknownListName": "none",
        "id": "AQMkADlhMTRkOGEzLWQ1M2QtNGVkNS04NjdmLWU0NzJhMjZmZWNmMwAuAAADKvwNgAMNPE_zFNRJXVrU1wEAhHKQZHItDEOVCn8U3xuA2AABmQeVPwAAAA=="
      }
    ]
  };
  const patchRequestData = {
    "importance": "low",
    "isReminderOn": false,
    "status": "notStarted",
    "title": "New task",
    "createdDateTime": "2020-10-28T10:30:20.9783659Z",
    "lastModifiedDateTime": "2020-10-28T10:30:21.3616801Z",
    "id": "AAMkADlhMTRkOGEzLWQ1M2QtNGVkNS04NjdmLWU0NzJhMjZmZWNmMwBGAAAAAAAq-A2AAw08T7MU1EldWtTXBwCEcpBkci0MQ5UKfxTfG4DYAAGZB5U-AACEcpBkci0MQ5UKfxTfG4DYAAGhnfKPAAA=",
    "body": {
      "content": "",
      "contentType": "text"
    }
  };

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
    (command as any).items = [];
    patchStub = sinon.stub(request, 'patch').callsFake(async (opts: any) => {
      if (opts.url === `https://graph.microsoft.com/v1.0/me/todo/lists/AQMkADlhMTRkOGEzLWQ1M2QtNGVkNS04NjdmLWU0NzJhMjZmZWNmMwAuAAADKvwNgAMNPE_zFNRJXVrU1wEAhHKQZHItDEOVCn8U3xuA2AABmQeVPwAAAA==/tasks/abc`) {
        return patchRequestData;
      }
      throw null;
    });


    sinon.stub(request, 'get').callsFake(async (opts: any) => {
      if (opts.url === `https://graph.microsoft.com/v1.0/me/todo/lists?$filter=displayName eq 'Tasks%20List'`) {
        return getRequestData;
      }
      throw null;
    });
  });

  afterEach(() => {
    sinonUtil.restore([
      request.get,
      request.patch,
      Date.now,
      cli.getSetting
    ]);
  });

  after(() => {
    sinon.restore();
    auth.connection.active = false;
  });

  it('has correct name', () => {
    assert.strictEqual(command.name, commands.TASK_SET);
  });

  it('has a description', () => {
    assert.notStrictEqual(command.description, null);
  });

  it('updates tasks for  list using listId', async () => {
    await command.action(logger, {
      options: commandOptionsSchema.parse({
        id: 'abc',
        title: "New task",
        listId: 'AQMkADlhMTRkOGEzLWQ1M2QtNGVkNS04NjdmLWU0NzJhMjZmZWNmMwAuAAADKvwNgAMNPE_zFNRJXVrU1wEAhHKQZHItDEOVCn8U3xuA2AABmQeVPwAAAA=='
      })
    });
    assert(loggerLogSpy.calledWith(patchRequestData));
  });

  it('updates tasks for list using listName (debug)', async () => {
    await command.action(logger, {
      options: commandOptionsSchema.parse({
        id: 'abc',
        title: "New task",
        listName: 'Tasks List',
        status: "notStarted",
        debug: true
      })
    });
    assert(loggerLogSpy.calledWith(patchRequestData));
  });

  it('updates tasks for list with bodyContent and bodyContentType', async () => {
    const bodyText = '<h3>Lorem ipsum</h3>';
    await command.action(logger, {
      options: commandOptionsSchema.parse({
        id: 'abc',
        title: 'New task',
        listId: 'AQMkADlhMTRkOGEzLWQ1M2QtNGVkNS04NjdmLWU0NzJhMjZmZWNmMwAuAAADKvwNgAMNPE_zFNRJXVrU1wEAhHKQZHItDEOVCn8U3xuA2AABmQeVPwAAAA==',
        status: "notStarted",
        bodyContent: bodyText,
        bodyContentType: 'html'
      })
    });

    assert.strictEqual(patchStub.lastCall.args[0].data.body.content, bodyText);
    assert.strictEqual(patchStub.lastCall.args[0].data.body.contentType, 'html');
  });

  it('updates tasks for list with bodyContent and no bodyContentType', async () => {
    const bodyText = 'Lorem ipsum';
    await command.action(logger, {
      options: commandOptionsSchema.parse({
        id: 'abc',
        title: 'New task',
        listId: 'AQMkADlhMTRkOGEzLWQ1M2QtNGVkNS04NjdmLWU0NzJhMjZmZWNmMwAuAAADKvwNgAMNPE_zFNRJXVrU1wEAhHKQZHItDEOVCn8U3xuA2AABmQeVPwAAAA==',
        status: "notStarted",
        bodyContent: bodyText
      })
    });

    assert.strictEqual(patchStub.lastCall.args[0].data.body.content, bodyText);
    assert.strictEqual(patchStub.lastCall.args[0].data.body.contentType, 'text');
  });

  it('updates tasks for list with importance', async () => {
    await command.action(logger, {
      options: commandOptionsSchema.parse({
        id: 'abc',
        title: 'New task',
        listId: 'AQMkADlhMTRkOGEzLWQ1M2QtNGVkNS04NjdmLWU0NzJhMjZmZWNmMwAuAAADKvwNgAMNPE_zFNRJXVrU1wEAhHKQZHItDEOVCn8U3xuA2AABmQeVPwAAAA==',
        status: "notStarted",
        importance: 'high'
      })
    });

    assert.strictEqual(patchStub.lastCall.args[0].data.importance, 'high');
  });

  it('updates tasks for list with dueDateTime', async () => {
    const dateTime = '2023-01-01';
    await command.action(logger, {
      options: commandOptionsSchema.parse({
        id: 'abc',
        title: 'New task',
        listId: 'AQMkADlhMTRkOGEzLWQ1M2QtNGVkNS04NjdmLWU0NzJhMjZmZWNmMwAuAAADKvwNgAMNPE_zFNRJXVrU1wEAhHKQZHItDEOVCn8U3xuA2AABmQeVPwAAAA==',
        status: "notStarted",
        dueDateTime: dateTime
      })
    });

    assert.deepStrictEqual(patchStub.lastCall.args[0].data.dueDateTime, { dateTime: dateTime, timeZone: 'Etc/GMT' });
  });

  it('updates tasks for list with reminderDateTime', async () => {
    const dateTime = '2023-01-01T12:00:00Z';
    await command.action(logger, {
      options: commandOptionsSchema.parse({
        id: 'abc',
        title: 'New task',
        listId: 'AQMkADlhMTRkOGEzLWQ1M2QtNGVkNS04NjdmLWU0NzJhMjZmZWNmMwAuAAADKvwNgAMNPE_zFNRJXVrU1wEAhHKQZHItDEOVCn8U3xuA2AABmQeVPwAAAA==',
        status: "notStarted",
        reminderDateTime: dateTime
      })
    });

    assert.deepStrictEqual(patchStub.lastCall.args[0].data.reminderDateTime, { dateTime: dateTime, timeZone: 'Etc/GMT' });
  });


  it('updates To Do task with categories ', async () => {
    await command.action(logger, {
      options: commandOptionsSchema.parse({
        id: 'abc',
        title: 'New task',
        listId: 'AQMkADlhMTRkOGEzLWQ1M2QtNGVkNS04NjdmLWU0NzJhMjZmZWNmMwAuAAADKvwNgAMNPE_zFNRJXVrU1wEAhHKQZHItDEOVCn8U3xuA2AABmQeVPwAAAA==',
        status: "notStarted",
        categories: 'None,Preset24'
      })
    });

    assert.deepStrictEqual(patchStub.lastCall.args[0].data.categories, ['None', 'Preset24']);
  });

  it('updates To Do task with completedDateTime', async () => {
    const dateTime = '2023-01-01';
    await command.action(logger, {
      options: commandOptionsSchema.parse({
        id: 'abc',
        title: 'New task',
        listId: 'AQMkADlhMTRkOGEzLWQ1M2QtNGVkNS04NjdmLWU0NzJhMjZmZWNmMwAuAAADKvwNgAMNPE_zFNRJXVrU1wEAhHKQZHItDEOVCn8U3xuA2AABmQeVPwAAAA==',
        completedDateTime: dateTime
      })
    });

    assert.deepStrictEqual(patchStub.lastCall.args[0].data.completedDateTime, { dateTime: dateTime, timeZone: 'Etc/GMT' });
  });

  it('updates To Do task with startDateTime', async () => {
    const dateTime = '2023-01-01';
    await command.action(logger, {
      options: commandOptionsSchema.parse({
        id: 'abc',
        title: 'New task',
        listId: 'AQMkADlhMTRkOGEzLWQ1M2QtNGVkNS04NjdmLWU0NzJhMjZmZWNmMwAuAAADKvwNgAMNPE_zFNRJXVrU1wEAhHKQZHItDEOVCn8U3xuA2AABmQeVPwAAAA==',
        startDateTime: dateTime
      })
    });

    assert.deepStrictEqual(patchStub.lastCall.args[0].data.startDateTime, { dateTime: dateTime, timeZone: 'Etc/GMT' });
  });

  it('rejects if no tasks list is found with the specified list name', async () => {
    sinonUtil.restore(request.get);
    sinon.stub(request, 'get').callsFake(async (opts: any) => {
      if (opts.url === `https://graph.microsoft.com/v1.0/me/todo/lists?$filter=displayName eq 'Tasks%20List'`) {
        return {
          "@odata.context": "https://graph.microsoft.com/v1.0/$metadata#users('4cb2b035-ad76-406c-bdc4-6c72ad403a22')/todo/lists",
          "value": []
        };
      }
      throw null;
    });

    await assert.rejects(command.action(logger, {
      options: commandOptionsSchema.parse({
        id: 'abc',
        title: "New task",
        listName: 'Tasks List',
        debug: true
      })
    }), new CommandError('The specified task list does not exist'));
  });

  it('handles error correctly', async () => {
    sinonUtil.restore(request.patch);
    sinon.stub(request, 'patch').rejects(new Error('An error has occurred'));

    await assert.rejects(command.action(logger, {
      options: commandOptionsSchema.parse({
        listName: "Tasks List",
        id: 'abc',
        title: "New task"
      })
    }), new CommandError('An error has occurred'));
  });

  it('fails validation if both listId and listName options are passed', async () => {
    sinon.stub(cli, 'getSetting').callsFake((settingName) => {
      if (settingName === settingsNames.prompt) {
        return false;
      }
      return getDefaultSettingValue(settingName);
    });
  });

  it('fails validation with unknown options', () => {
    const actual = commandOptionsSchema.safeParse({ id: 'AAMkAGI3NDhlZmQzLWQxYjAtNGJjNy04NmYwLWQ0M2IzZTNlMDUwNABGAAAAAACQ1l2jfH6VSZraktP8Z7auBwCbV93BagWITZhL3J6BMqhjAAAAAAESAACbV93BagWITZhL3J6BMqhjAAACqhRpAAA=', listId: 'AAMkAGI3NDhlZmQzLWQxYjAtNGJjNy04NmYwLWQ0M2IzZTNlMDUwNAAuAAAAAACQ1l2jfH6VSZraktP8Z7auAQCbV93BagWITZhL3J6BMqhjAAAAAAESAAA=', unknownOption: 'value' });
    assert.strictEqual(actual.success, false);
  });

  it('fails validation if id is not specified', () => {
    const actual = commandOptionsSchema.safeParse({ listId: 'AAMkAGI3NDhlZmQzLWQxYjAtNGJjNy04NmYwLWQ0M2IzZTNlMDUwNAAuAAAAAACQ1l2jfH6VSZraktP8Z7auAQCbV93BagWITZhL3J6BMqhjAAAAAAESAAA=' });
    assert.strictEqual(actual.success, false);
  });

  it('fails validation if neither listId nor listName is specified', () => {
    const actual = commandOptionsSchema.safeParse({ id: 'AAMkAGI3NDhlZmQzLWQxYjAtNGJjNy04NmYwLWQ0M2IzZTNlMDUwNABGAAAAAACQ1l2jfH6VSZraktP8Z7auBwCbV93BagWITZhL3J6BMqhjAAAAAAESAACbV93BagWITZhL3J6BMqhjAAACqhRpAAA=' });
    assert.strictEqual(actual.success, false);
  });

  it('fails validation if both listId and listName are specified', () => {
    const actual = commandOptionsSchema.safeParse({ id: 'AAMkAGI3NDhlZmQzLWQxYjAtNGJjNy04NmYwLWQ0M2IzZTNlMDUwNABGAAAAAACQ1l2jfH6VSZraktP8Z7auBwCbV93BagWITZhL3J6BMqhjAAAAAAESAACbV93BagWITZhL3J6BMqhjAAACqhRpAAA=', listId: 'AAMkAGI3NDhlZmQzLWQxYjAtNGJjNy04NmYwLWQ0M2IzZTNlMDUwNAAuAAAAAACQ1l2jfH6VSZraktP8Z7auAQCbV93BagWITZhL3J6BMqhjAAAAAAESAAA=', listName: 'Tasks List' });
    assert.strictEqual(actual.success, false);
  });

  it('fails validation if neither listId nor listName options are passed', async () => {
    sinon.stub(cli, 'getSetting').callsFake((settingName) => {
      if (settingName === settingsNames.prompt) {
        return false;
      }

      return getDefaultSettingValue(settingName);
    });
  });

  it('passes validation if only listId is specified', () => {
    const actual = commandOptionsSchema.safeParse({ id: 'AAMkAGI3NDhlZmQzLWQxYjAtNGJjNy04NmYwLWQ0M2IzZTNlMDUwNABGAAAAAACQ1l2jfH6VSZraktP8Z7auBwCbV93BagWITZhL3J6BMqhjAAAAAAESAACbV93BagWITZhL3J6BMqhjAAACqhRpAAA=', listId: 'AAMkAGI3NDhlZmQzLWQxYjAtNGJjNy04NmYwLWQ0M2IzZTNlMDUwNAAuAAAAAACQ1l2jfH6VSZraktP8Z7auAQCbV93BagWITZhL3J6BMqhjAAAAAAESAAA=' });
    assert.strictEqual(actual.success, true);
  });

  it('passes validation if only listName is specified', () => {
    const actual = commandOptionsSchema.safeParse({ id: 'AAMkAGI3NDhlZmQzLWQxYjAtNGJjNy04NmYwLWQ0M2IzZTNlMDUwNABGAAAAAACQ1l2jfH6VSZraktP8Z7auBwCbV93BagWITZhL3J6BMqhjAAAAAAESAACbV93BagWITZhL3J6BMqhjAAACqhRpAAA=', listName: 'Tasks List' });
    assert.strictEqual(actual.success, true);
  });

  it('fails validation when invalid status is specified', () => {
    const actual = commandOptionsSchema.safeParse({ id: 'AAMkAGI3NDhlZmQzLWQxYjAtNGJjNy04NmYwLWQ0M2IzZTNlMDUwNABGAAAAAACQ1l2jfH6VSZraktP8Z7auBwCbV93BagWITZhL3J6BMqhjAAAAAAESAACbV93BagWITZhL3J6BMqhjAAACqhRpAAA=', listId: 'AAMkAGI3NDhlZmQzLWQxYjAtNGJjNy04NmYwLWQ0M2IzZTNlMDUwNAAuAAAAAACQ1l2jfH6VSZraktP8Z7auAQCbV93BagWITZhL3J6BMqhjAAAAAAESAAA=', status: 'invalid' });
    assert.strictEqual(actual.success, false);
  });

  it('fails validation if id not passed', async () => {
    sinon.stub(cli, 'getSetting').callsFake((settingName) => {
      if (settingName === settingsNames.prompt) {
        return false;
      }

      return getDefaultSettingValue(settingName);
    });

    const actual = await command.validate({
      options: {
        title: 'New Task',
        listName: 'Tasks List'
      }
    }, commandInfo);
    assert.notStrictEqual(actual, true);
  });

  it('fails validation when status is specified in different casing', () => {
    const actual = commandOptionsSchema.safeParse({ id: 'AAMkAGI3NDhlZmQzLWQxYjAtNGJjNy04NmYwLWQ0M2IzZTNlMDUwNABGAAAAAACQ1l2jfH6VSZraktP8Z7auBwCbV93BagWITZhL3J6BMqhjAAAAAAESAACbV93BagWITZhL3J6BMqhjAAACqhRpAAA=', listId: 'AAMkAGI3NDhlZmQzLWQxYjAtNGJjNy04NmYwLWQ0M2IzZTNlMDUwNAAuAAAAAACQ1l2jfH6VSZraktP8Z7auAQCbV93BagWITZhL3J6BMqhjAAAAAAESAAA=', status: 'NOTSTARTED' });
    assert.strictEqual(actual.success, false);
  });

  it('fails validation when invalid bodyContentType is specified', () => {
    const actual = commandOptionsSchema.safeParse({ id: 'AAMkAGI3NDhlZmQzLWQxYjAtNGJjNy04NmYwLWQ0M2IzZTNlMDUwNABGAAAAAACQ1l2jfH6VSZraktP8Z7auBwCbV93BagWITZhL3J6BMqhjAAAAAAESAACbV93BagWITZhL3J6BMqhjAAACqhRpAAA=', listId: 'AAMkAGI3NDhlZmQzLWQxYjAtNGJjNy04NmYwLWQ0M2IzZTNlMDUwNAAuAAAAAACQ1l2jfH6VSZraktP8Z7auAQCbV93BagWITZhL3J6BMqhjAAAAAAESAAA=', bodyContentType: 'invalid' });
    assert.strictEqual(actual.success, false);
  });

  it('fails validation when invalid importance is specified', () => {
    const actual = commandOptionsSchema.safeParse({ id: 'AAMkAGI3NDhlZmQzLWQxYjAtNGJjNy04NmYwLWQ0M2IzZTNlMDUwNABGAAAAAACQ1l2jfH6VSZraktP8Z7auBwCbV93BagWITZhL3J6BMqhjAAAAAAESAACbV93BagWITZhL3J6BMqhjAAACqhRpAAA=', listId: 'AAMkAGI3NDhlZmQzLWQxYjAtNGJjNy04NmYwLWQ0M2IzZTNlMDUwNAAuAAAAAACQ1l2jfH6VSZraktP8Z7auAQCbV93BagWITZhL3J6BMqhjAAAAAAESAAA=', importance: 'invalid' });
    assert.strictEqual(actual.success, false);
  });

  it('fails validation when invalid dueDateTime is specified', () => {
    const actual = commandOptionsSchema.safeParse({ id: 'AAMkAGI3NDhlZmQzLWQxYjAtNGJjNy04NmYwLWQ0M2IzZTNlMDUwNABGAAAAAACQ1l2jfH6VSZraktP8Z7auBwCbV93BagWITZhL3J6BMqhjAAAAAAESAACbV93BagWITZhL3J6BMqhjAAACqhRpAAA=', listId: 'AAMkAGI3NDhlZmQzLWQxYjAtNGJjNy04NmYwLWQ0M2IzZTNlMDUwNAAuAAAAAACQ1l2jfH6VSZraktP8Z7auAQCbV93BagWITZhL3J6BMqhjAAAAAAESAAA=', dueDateTime: 'invalid' });
    assert.strictEqual(actual.success, false);
  });

  it('fails validation when invalid reminderDateTime is specified', () => {
    const actual = commandOptionsSchema.safeParse({ id: 'AAMkAGI3NDhlZmQzLWQxYjAtNGJjNy04NmYwLWQ0M2IzZTNlMDUwNABGAAAAAACQ1l2jfH6VSZraktP8Z7auBwCbV93BagWITZhL3J6BMqhjAAAAAAESAACbV93BagWITZhL3J6BMqhjAAACqhRpAAA=', listId: 'AAMkAGI3NDhlZmQzLWQxYjAtNGJjNy04NmYwLWQ0M2IzZTNlMDUwNAAuAAAAAACQ1l2jfH6VSZraktP8Z7auAQCbV93BagWITZhL3J6BMqhjAAAAAAESAAA=', reminderDateTime: 'invalid' });
    assert.strictEqual(actual.success, false);
  });

  it('fails validation when invalid completedDateTime is specified', () => {
    const actual = commandOptionsSchema.safeParse({ id: 'AAMkAGI3NDhlZmQzLWQxYjAtNGJjNy04NmYwLWQ0M2IzZTNlMDUwNABGAAAAAACQ1l2jfH6VSZraktP8Z7auBwCbV93BagWITZhL3J6BMqhjAAAAAAESAACbV93BagWITZhL3J6BMqhjAAACqhRpAAA=', listId: 'AAMkAGI3NDhlZmQzLWQxYjAtNGJjNy04NmYwLWQ0M2IzZTNlMDUwNAAuAAAAAACQ1l2jfH6VSZraktP8Z7auAQCbV93BagWITZhL3J6BMqhjAAAAAAESAAA=', completedDateTime: 'invalid' });
    assert.strictEqual(actual.success, false);
  });

  it('fails validation when invalid startDateTime is specified', () => {
    const actual = commandOptionsSchema.safeParse({ id: 'AAMkAGI3NDhlZmQzLWQxYjAtNGJjNy04NmYwLWQ0M2IzZTNlMDUwNABGAAAAAACQ1l2jfH6VSZraktP8Z7auBwCbV93BagWITZhL3J6BMqhjAAAAAAESAACbV93BagWITZhL3J6BMqhjAAACqhRpAAA=', listId: 'AAMkAGI3NDhlZmQzLWQxYjAtNGJjNy04NmYwLWQ0M2IzZTNlMDUwNAAuAAAAAACQ1l2jfH6VSZraktP8Z7auAQCbV93BagWITZhL3J6BMqhjAAAAAAESAAA=', startDateTime: 'invalid' });
    assert.strictEqual(actual.success, false);
  });

  it('passes validation when all options are valid', () => {
    const actual = commandOptionsSchema.safeParse({ id: 'AAMkAGI3NDhlZmQzLWQxYjAtNGJjNy04NmYwLWQ0M2IzZTNlMDUwNABGAAAAAACQ1l2jfH6VSZraktP8Z7auBwCbV93BagWITZhL3J6BMqhjAAAAAAESAACbV93BagWITZhL3J6BMqhjAAACqhRpAAA=', listId: 'AAMkAGI3NDhlZmQzLWQxYjAtNGJjNy04NmYwLWQ0M2IzZTNlMDUwNAAuAAAAAACQ1l2jfH6VSZraktP8Z7auAQCbV93BagWITZhL3J6BMqhjAAAAAAESAAA=', title: 'Task', status: 'completed', bodyContent: 'body', bodyContentType: 'HTML', importance: 'High', dueDateTime: '2023-01-01T00:00:00Z', reminderDateTime: '2023-01-01T00:00:00Z', categories: 'a,b', completedDateTime: '2023-01-01T00:00:00Z', startDateTime: '2023-01-01T00:00:00Z' });
    assert.strictEqual(actual.success, true);
  });
});
