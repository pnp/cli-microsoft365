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
import command, { options } from './task-list.js';

import { getDefaultSettingValue, settingsNames } from '../../../../settingsNames.js';
import { accessToken } from '../../../../utils/accessToken.js';

describe(commands.TASK_LIST, () => {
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
    assert.strictEqual(command.name, commands.TASK_LIST);
  });

  it('has a description', () => {
    assert.notStrictEqual(command.description, null);
  });

  it('defines correct properties for the default output', () => {
    assert.deepStrictEqual(command.defaultProperties(), ['id', 'title', 'status', 'createdDateTime', 'lastModifiedDateTime']);
  });

  it('fails validation if both listId and listName options are passed', async () => {
    sinon.stub(cli, 'getSetting').callsFake((settingName) => {
      if (settingName === settingsNames.prompt) {
        return false;
      }

      return getDefaultSettingValue(settingName);
    });

    const actual = await command.validate({
      options: {
        listId: 'AQMkAGYzNjMxYTU4LTJjZjYtNDlhMi1iMzQ2LWVmMTU3YmUzOGM5MAAuAAADMN-7V4K8g0q_adetip1DygEAxMBBaLl1lk_dAn8KkjfXKQABF-BAgwAAAA==',
        listName: 'Tasks List'
      }
    }, commandInfo);
    assert.notStrictEqual(actual, true);
  });

  it('fails validation if neither listId nor listName options are passed', async () => {
    sinon.stub(cli, 'getSetting').callsFake((settingName) => {
      if (settingName === settingsNames.prompt) {
        return false;
      }

      return getDefaultSettingValue(settingName);
    });

    const actual = await command.validate({
      options: {
      }
    }, commandInfo);
    assert.notStrictEqual(actual, true);
  });

  it('fails to get ToDo Task list when the specified task list does not exist', async () => {
    sinon.stub(request, 'get').callsFake(async (opts) => {
      if ((opts.url as string).indexOf(`/me/todo/lists?$filter=displayName eq '`) > -1) {
        return { value: [] };
      }
      throw 'The specified task list does not exist';
    });

    await assert.rejects(command.action(logger, { options: commandOptionsSchema.parse({ listName: 'Tasks List' }) }), new CommandError('The specified task list does not exist'));
  });

  it('lists To Do tasks using listId in JSON output mode', async () => {
    sinon.stub(request, 'get').callsFake(async (opts) => {
      if ((opts.url as string).indexOf(`/tasks`) > -1) {
        return {
          value: [
            {
              "importance": "normal",
              "isReminderOn": false,
              "status": "notStarted",
              "title": "Stay healthy",
              "createdDateTime": "2020-11-01T17:13:13.9582172Z",
              "lastModifiedDateTime": "2020-11-01T17:13:15.1645231Z",
              "id": "AAMkAGYzNjMxYTU4LTJjZjYtNDlhMi1iMzQ2LWVmMTU3YmUzOGM5MABGAAAAAAAw3-tXgryDSr5p162KnUPKBwDEwEFouXWWT50CfwqSN9cpAAEX8ECDAADEwEFouXWWT50CfwqSN9cpAAEX8GuPAAA=",
              "body": {
                "content": "",
                "contentType": "text"
              }
            },
            {
              "importance": "normal",
              "isReminderOn": false,
              "status": "notStarted",
              "title": "Eat food",
              "createdDateTime": "2020-11-01T17:13:10.7970391Z",
              "lastModifiedDateTime": "2020-11-01T17:13:13.1037095Z",
              "id": "AAMkAGYzNjMxYTU4LTJjZjYtNDlhMi1iMzQ2LWVmMTU3YmUzOGM5MABGAAAAAAAw3-tXgryDSr5p162KnUPKBwDEwEFouXWWT50CfwqSN9cpAAEX8ECDAADEwEFouXWWT50CfwqSN9cpAAEX8GuOAAA=",
              "body": {
                "content": "",
                "contentType": "text"
              }
            }
          ]
        };
      }

      throw 'Invalid request';
    });

    await command.action(logger, {
      options: commandOptionsSchema.parse({
        output: 'json',
        listId: "AQMkAGYzNjMxYTU4LTJjZjYtNDlhMi1iMzQ2LWVmMTU3YmUzOGM5MAAuAAADMN-7V4K8g0q_adetip1DygEAxMBBaLl1lk_dAn8KkjfXKQABF-BAgwAAAA=="
      })
    });
    assert(loggerLogSpy.calledWith(
      [
        {
          "importance": "normal",
          "isReminderOn": false,
          "status": "notStarted",
          "title": "Stay healthy",
          "createdDateTime": "2020-11-01T17:13:13.9582172Z",
          "lastModifiedDateTime": "2020-11-01T17:13:15.1645231Z",
          "id": "AAMkAGYzNjMxYTU4LTJjZjYtNDlhMi1iMzQ2LWVmMTU3YmUzOGM5MABGAAAAAAAw3-tXgryDSr5p162KnUPKBwDEwEFouXWWT50CfwqSN9cpAAEX8ECDAADEwEFouXWWT50CfwqSN9cpAAEX8GuPAAA=",
          "body": {
            "content": "",
            "contentType": "text"
          }
        },
        {
          "importance": "normal",
          "isReminderOn": false,
          "status": "notStarted",
          "title": "Eat food",
          "createdDateTime": "2020-11-01T17:13:10.7970391Z",
          "lastModifiedDateTime": "2020-11-01T17:13:13.1037095Z",
          "id": "AAMkAGYzNjMxYTU4LTJjZjYtNDlhMi1iMzQ2LWVmMTU3YmUzOGM5MABGAAAAAAAw3-tXgryDSr5p162KnUPKBwDEwEFouXWWT50CfwqSN9cpAAEX8ECDAADEwEFouXWWT50CfwqSN9cpAAEX8GuOAAA=",
          "body": {
            "content": "",
            "contentType": "text"
          }
        }
      ]
    ));
  });

  it('lists To Do tasks using listName', async () => {
    sinon.stub(request, 'get').callsFake(async (opts) => {
      if ((opts.url as string).indexOf(`/me/todo/lists?$filter=displayName eq '`) > -1) {
        return {
          "@odata.context": "https://graph.microsoft.com/v1.0/$metadata#users('e1251b10-1ba4-49e3-b35a-933e3f21772b')/todo/lists",
          "value": [
            {
              "@odata.etag": "W/\"xMBBaLl1lk+dAn8KkjfXKQABF7wr8w==\"",
              "displayName": "Tasks List",
              "isOwner": true,
              "isShared": false,
              "wellknownListName": "none",
              "id": "AQMkAGYzNjMxYTU4LTJjZjYtNDlhMi1iMzQ2LWVmMTU3YmUzOGM5MAAuAAADMN-7V4K8g0q_adetip1DygEAxMBBaLl1lk_dAn8KkjfXKQABF-BAgwAAAA=="
            }
          ]
        };
      }

      if ((opts.url as string).indexOf(`/tasks`) > -1) {
        return {
          "@odata.context": "https://graph.microsoft.com/v1.0/$metadata#users('e1251b10-1ba4-49e3-b35a-933e3f21772b')/todo/lists('AQMkAGYzNjMxYTU4LTJjZjYtNDlhMi1iMzQ2LWVmMTU3YmUzOGM5MAAuAAADMN-7V4K8g0q_adetip1DygEAxMBBaLl1lk_dAn8KkjfXKQABF-BAgwAAAA%3D%3D')/tasks",
          "value": [
            {
              "id": "AAMkAGYzNjMxYTU4LTJjZjYtNDlhMi1iMzQ2LWVmMTU3YmUzOGM5MABGAAAAAAAw3-tXgryDSr5p162KnUPKBwDEwEFouXWWT50CfwqSN9cpAAEX8ECDAADEwEFouXWWT50CfwqSN9cpAAEX8GuPAAA=",
              "title": "Stay healthy",
              "status": "notStarted",
              "createdDateTime": "2020-11-01T17:13:13.9582172Z",
              "lastModifiedDateTime": "2020-11-01T17:13:15.1645231Z"
            },
            {
              "id": "AAMkAGYzNjMxYTU4LTJjZjYtNDlhMi1iMzQ2LWVmMTU3YmUzOGM5MABGAAAAAAAw3-tXgryDSr5p162KnUPKBwDEwEFouXWWT50CfwqSN9cpAAEX8ECDAADEwEFouXWWT50CfwqSN9cpAAEX8GuOAAA=",
              "title": "Eat food",
              "status": "notStarted",
              "createdDateTime": "2020-11-01T17:13:10.7970391Z",
              "lastModifiedDateTime": "2020-11-01T17:13:13.1037095Z"
            }
          ]
        };
      }

      throw 'Invalid request';
    });

    await command.action(logger, {
      options: commandOptionsSchema.parse({
        listName: 'Tasks List',
        output: 'text'
      })
    });
    const actual = JSON.stringify(log[log.length - 1]);
    const expected = JSON.stringify([
      {
        "id": "AAMkAGYzNjMxYTU4LTJjZjYtNDlhMi1iMzQ2LWVmMTU3YmUzOGM5MABGAAAAAAAw3-tXgryDSr5p162KnUPKBwDEwEFouXWWT50CfwqSN9cpAAEX8ECDAADEwEFouXWWT50CfwqSN9cpAAEX8GuPAAA=",
        "title": "Stay healthy",
        "status": "notStarted",
        "createdDateTime": "2020-11-01T17:13:13.9582172Z",
        "lastModifiedDateTime": "2020-11-01T17:13:15.1645231Z"
      },
      {
        "id": "AAMkAGYzNjMxYTU4LTJjZjYtNDlhMi1iMzQ2LWVmMTU3YmUzOGM5MABGAAAAAAAw3-tXgryDSr5p162KnUPKBwDEwEFouXWWT50CfwqSN9cpAAEX8ECDAADEwEFouXWWT50CfwqSN9cpAAEX8GuOAAA=",
        "title": "Eat food",
        "status": "notStarted",
        "createdDateTime": "2020-11-01T17:13:10.7970391Z",
        "lastModifiedDateTime": "2020-11-01T17:13:13.1037095Z"
      }
    ]);
    assert.strictEqual(actual, expected);
  });

  it('fails validation with unknown options', () => {
    const actual = commandOptionsSchema.safeParse({ listId: 'AAMkAGI3NDhlZmQzLWQxYjAtNGJjNy04NmYwLWQ0M2IzZTNlMDUwNAAuAAAAAACQ1l2jfH6VSZraktP8Z7auAQCbV93BagWITZhL3J6BMqhjAAAAAAESAAA=', unknownOption: 'value' });
    assert.strictEqual(actual.success, false);
  });

  it('fails validation if neither listId nor listName is specified', () => {
    const actual = commandOptionsSchema.safeParse({});
    assert.strictEqual(actual.success, false);
  });

  it('fails validation if both listId and listName are specified', () => {
    const actual = commandOptionsSchema.safeParse({ listId: 'AAMkAGI3NDhlZmQzLWQxYjAtNGJjNy04NmYwLWQ0M2IzZTNlMDUwNAAuAAAAAACQ1l2jfH6VSZraktP8Z7auAQCbV93BagWITZhL3J6BMqhjAAAAAAESAAA=', listName: 'Tasks List' });
    assert.strictEqual(actual.success, false);
  });

  it('passes validation if only listId is specified', () => {
    const actual = commandOptionsSchema.safeParse({ listId: 'AAMkAGI3NDhlZmQzLWQxYjAtNGJjNy04NmYwLWQ0M2IzZTNlMDUwNAAuAAAAAACQ1l2jfH6VSZraktP8Z7auAQCbV93BagWITZhL3J6BMqhjAAAAAAESAAA=' });
    assert.strictEqual(actual.success, true);
  });

  it('passes validation if only listName is specified', () => {
    const actual = commandOptionsSchema.safeParse({ listName: 'Tasks List' });
    assert.strictEqual(actual.success, true);
  });
});
