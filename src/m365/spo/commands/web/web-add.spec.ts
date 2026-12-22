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
import commands from '../../commands.js';
import command, { options } from './web-add.js';
import { getDefaultSettingValue, settingsNames } from '../../../../settingsNames.js';

describe(commands.WEB_ADD, () => {
  let log: any[];
  let logger: Logger;
  let loggerLogSpy: sinon.SinonSpy;
  let commandInfo: CommandInfo;
  let commandOptionsSchema: typeof options;

  before(() => {
    sinon.stub(auth, 'restoreAuth').resolves();
    sinon.stub(telemetry, 'trackEvent').resolves();
    sinon.stub(pid, 'getProcessName').returns('');
    sinon.stub(session, 'getId').returns('');
    sinon.stub(spo, 'getRequestDigest').resolves({
      FormDigestValue: 'ABC',
      FormDigestTimeoutSeconds: 1800,
      FormDigestExpiresAt: new Date(),
      WebFullUrl: 'https://contoso.sharepoint.com'
    });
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
  });

  it('has correct name', () => {
    assert.strictEqual(command.name, commands.WEB_ADD);
  });

  it('has a description', () => {
    assert.notStrictEqual(command.description, null);
  });

  it('excludes options from URL processing', () => {
    assert.deepStrictEqual((command as any).getExcludedOptionsWithUrls(), ['url']);
  });

  it('creates web without inheriting the navigation', async () => {
    let configuredNavigation: boolean = false;

    sinon.stub(request, 'post').callsFake(async (opts) => {
      if (opts.url === 'https://contoso.sharepoint.com/_api/web/webinfos/add') {
        return {
          Configuration: 0,
          Created: "2018-01-24T18:24:20",
          Description: '',
          Id: "08385b9a-8d5f-4ee9-ac98-bf6984c1856b",
          Language: opts.data.parameters.Language,
          LastItemModifiedDate: "2018-01-24T18:24:27Z",
          LastItemUserModifiedDate: "2018-01-24T18:24:27Z",
          ServerRelativeUrl: `/${opts.data.parameters.Url}`,
          Title: opts.data.parameters.Title,
          WebTemplate: "STS",
          WebTemplateId: 0
        };
      }

      if ((opts.url as string).indexOf('/_vti_bin/client.svc/ProcessQuery') > -1) {
        configuredNavigation = true;
      }

      throw 'Invalid request';
    });
    await command.action(logger, {
      options: commandOptionsSchema.parse({
        title: "subsite",
        url: "subsite",
        parentWebUrl: "https://contoso.sharepoint.com",
        webTemplate: "STS#0",
        locale: 1033,
        breakInheritance: true,
        inheritNavigation: false,
        debug: true
      })
    });
    assert(loggerLogSpy.calledWith({
      Configuration: 0,
      Created: "2018-01-24T18:24:20",
      Description: '',
      Id: "08385b9a-8d5f-4ee9-ac98-bf6984c1856b",
      Language: 1033,
      LastItemModifiedDate: "2018-01-24T18:24:27Z",
      LastItemUserModifiedDate: "2018-01-24T18:24:27Z",
      ServerRelativeUrl: "/subsite",
      Title: "subsite",
      WebTemplate: "STS",
      WebTemplateId: 0
    }), 'Invalid web info');
    assert.strictEqual(configuredNavigation, false, 'Configured inheriting navigation while not expected');
  });

  it('creates web and does not set the inherit navigation (Noscript enabled)', async () => {
    let configuredNavigation: boolean = false;

    sinon.stub(request, 'post').callsFake(async (opts) => {
      if (opts.url === 'https://contoso.sharepoint.com/_api/web/webinfos/add') {
        return {
          Configuration: 0,
          Created: "2018-01-24T18:24:20",
          Description: "subsite",
          Id: "08385b9a-8d5f-4ee9-ac98-bf6984c1856b",
          Language: 1033,
          LastItemModifiedDate: "2018-01-24T18:24:27Z",
          LastItemUserModifiedDate: "2018-01-24T18:24:27Z",
          ServerRelativeUrl: "/subsite",
          Title: "subsite",
          WebTemplate: "STS",
          WebTemplateId: 0
        };
      }

      if ((opts.url as string).indexOf('/_vti_bin/client.svc/ProcessQuery') > -1) {
        configuredNavigation = true;
      }

      throw 'Invalid request';
    });
    sinon.stub(request, 'get').callsFake(async (opts) => {
      if ((opts.url as string).indexOf('_api/web/effectivebasepermissions') > -1) {
        // PermissionKind.ManageLists, PermissionKind.AddListItems, PermissionKind.DeleteListItems
        return {
          High: 2058,
          Low: 0
        };
      }

      throw 'Invalid request';
    });
    await command.action(logger, {
      options: commandOptionsSchema.parse({
        title: "subsite",
        url: "subsite",
        parentWebUrl: "https://contoso.sharepoint.com",
        webTemplate: "STS#0",
        inheritNavigation: true,
        locale: 1033
      })
    });
    assert(loggerLogSpy.calledWith({
      Configuration: 0,
      Created: "2018-01-24T18:24:20",
      Description: "subsite",
      Id: "08385b9a-8d5f-4ee9-ac98-bf6984c1856b",
      Language: 1033,
      LastItemModifiedDate: "2018-01-24T18:24:27Z",
      LastItemUserModifiedDate: "2018-01-24T18:24:27Z",
      ServerRelativeUrl: "/subsite",
      Title: "subsite",
      WebTemplate: "STS",
      WebTemplateId: 0
    }), 'Incorrect web info');
    assert.strictEqual(configuredNavigation, false, 'Configured inheriting navigation while not expected');
  });

  it('creates web and does not set the inherit navigation (Noscript enabled; debug)', async () => {
    let configuredNavigation: boolean = false;

    sinon.stub(request, 'post').callsFake(async (opts) => {
      if ((opts.url as string).indexOf('_api/web/webinfos/add') > -1) {
        return {
          Configuration: 0,
          Created: "2018-01-24T18:24:20",
          Description: "subsite",
          Id: "08385b9a-8d5f-4ee9-ac98-bf6984c1856b",
          Language: 1033,
          LastItemModifiedDate: "2018-01-24T18:24:27Z",
          LastItemUserModifiedDate: "2018-01-24T18:24:27Z",
          ServerRelativeUrl: "/subsite",
          Title: "subsite",
          WebTemplate: "STS",
          WebTemplateId: 0
        };
      }

      if ((opts.url as string).indexOf('/_vti_bin/client.svc/ProcessQuery') > -1) {
        configuredNavigation = true;
      }

      throw 'Invalid request';
    });
    sinon.stub(request, 'get').callsFake(async (opts) => {
      if ((opts.url as string).indexOf('_api/web/effectivebasepermissions') > -1) {
        // PermissionKind.ManageLists, PermissionKind.AddListItems, PermissionKind.DeleteListItems
        return {
          High: 2058,
          Low: 0
        };
      }

      throw 'Invalid request';
    });
    await command.action(logger, {
      options: commandOptionsSchema.parse({
        title: "subsite",
        url: "subsite",
        parentWebUrl: "https://contoso.sharepoint.com",
        webTemplate: "STS#0",
        inheritNavigation: true,
        locale: 1033,
        debug: true
      })
    });
    assert(loggerLogSpy.calledWith({
      Configuration: 0,
      Created: "2018-01-24T18:24:20",
      Description: "subsite",
      Id: "08385b9a-8d5f-4ee9-ac98-bf6984c1856b",
      Language: 1033,
      LastItemModifiedDate: "2018-01-24T18:24:27Z",
      LastItemUserModifiedDate: "2018-01-24T18:24:27Z",
      ServerRelativeUrl: "/subsite",
      Title: "subsite",
      WebTemplate: "STS",
      WebTemplateId: 0
    }), 'Incorrect web info');
    assert.strictEqual(configuredNavigation, false, 'Configured inheriting navigation while not expected');
  });

  it('creates web and inherits the navigation (debug)', async () => {
    let configuredNavigation: boolean = false;

    // Create web
    sinon.stub(request, 'post').callsFake(async (opts) => {
      if ((opts.url as string).indexOf('_api/web/webinfos/add') > -1) {
        return {
          Configuration: 0,
          Created: "2018-01-24T18:24:20",
          Description: "subsite",
          Id: "08385b9a-8d5f-4ee9-ac98-bf6984c1856b",
          Language: 1033,
          LastItemModifiedDate: "2018-01-24T18:24:27Z",
          LastItemUserModifiedDate: "2018-01-24T18:24:27Z",
          ServerRelativeUrl: "/subsite",
          Title: "subsite",
          WebTemplate: "STS",
          WebTemplateId: 0
        };
      }

      if ((opts.url as string).indexOf('_vti_bin/client.svc/ProcessQuery') > -1 &&
        opts.data.indexOf("UseShared") > -1) {
        configuredNavigation = true;

        return JSON.stringify([
          {
            "SchemaVersion": "15.0.0.0", "LibraryVersion": "16.0.7317.1203", "ErrorInfo": null, "TraceCorrelationId": "4556449e-0067-4000-1529-39a0d88e307d"
          }, 1, {
            "IsNull": false
          }, 3, {
            "IsNull": false
          }, 5, {
            "IsNull": false
          }, 7, {
            "_ObjectType_": "SP.Navigation", "UseShared": true
          }
        ]);
      }

      throw 'Invalid request';
    });
    // Full permission.
    sinon.stub(request, 'get').callsFake(async (opts) => {
      if ((opts.url as string).indexOf('_api/web/effectivebasepermissions') > -1) {
        return {
          High: 2147483647,
          Low: 4294967295
        };
      }

      throw 'Invalid request';
    });

    await command.action(logger, {
      options: commandOptionsSchema.parse({
        title: "subsite",
        url: "subsite",
        parentWebUrl: "https://contoso.sharepoint.com",
        webTemplate: "STS#0",
        inheritNavigation: true,
        locale: 1033,
        debug: true
      })
    });
    assert.strictEqual(configuredNavigation, true);
  });

  it('creates web and inherits the navigation', async () => {
    let configuredNavigation: boolean = false;

    // Create web
    sinon.stub(request, 'post').callsFake(async (opts) => {
      if ((opts.url as string).indexOf('_api/web/webinfos/add') > -1) {
        return {
          Configuration: 0,
          Created: "2018-01-24T18:24:20",
          Description: "subsite",
          Id: "08385b9a-8d5f-4ee9-ac98-bf6984c1856b",
          Language: 1033,
          LastItemModifiedDate: "2018-01-24T18:24:27Z",
          LastItemUserModifiedDate: "2018-01-24T18:24:27Z",
          ServerRelativeUrl: "/subsite",
          Title: "subsite",
          WebTemplate: "STS",
          WebTemplateId: 0
        };
      }

      if ((opts.url as string).indexOf('_vti_bin/client.svc/ProcessQuery') > -1 &&
        opts.data.indexOf("UseShared") > -1) {
        configuredNavigation = true;

        return JSON.stringify([
          {
            "SchemaVersion": "15.0.0.0", "LibraryVersion": "16.0.7317.1203", "ErrorInfo": null, "TraceCorrelationId": "4556449e-0067-4000-1529-39a0d88e307d"
          }, 1, {
            "IsNull": false
          }, 3, {
            "IsNull": false
          }, 5, {
            "IsNull": false
          }, 7, {
            "_ObjectType_": "SP.Navigation", "UseShared": true
          }
        ]);
      }

      throw 'Invalid request';
    });
    // Full permission.
    sinon.stub(request, 'get').callsFake(async (opts) => {
      if ((opts.url as string).indexOf('_api/web/effectivebasepermissions') > -1) {
        return {
          High: 2147483647,
          Low: 4294967295
        };
      }

      throw 'Invalid request';
    });

    await command.action(logger, {
      options: commandOptionsSchema.parse({
        title: "subsite",
        url: "subsite",
        parentWebUrl: "https://contoso.sharepoint.com",
        webTemplate: "STS#0",
        inheritNavigation: true,
        locale: 1033
      })
    });
    assert.strictEqual(configuredNavigation, true);
  });

  it('correctly handles the set inheritNavigation error', async () => {
    sinon.stub(request, 'post').callsFake(async (opts) => {
      // Create web
      if ((opts.url as string).indexOf('_api/web/webinfos/add') > -1) {
        return {
          Configuration: 0,
          Created: "2018-01-24T18:24:20",
          Description: "subsite",
          Id: "08385b9a-8d5f-4ee9-ac98-bf6984c1856b",
          Language: 1033,
          LastItemModifiedDate: "2018-01-24T18:24:27Z",
          LastItemUserModifiedDate: "2018-01-24T18:24:27Z",
          ServerRelativeUrl: "/subsite",
          Title: "subsite",
          WebTemplate: "STS",
          WebTemplateId: 0
        };
      }

      if ((opts.url as string).indexOf('_vti_bin/client.svc/ProcessQuery') > -1) {
        // SetInheritNavigation failed.
        return JSON.stringify([
          {
            "SchemaVersion": "15.0.0.0", "LibraryVersion": "16.0.7303.1206", "ErrorInfo": {
              "ErrorMessage": "An error has occurred.", "ErrorValue": null, "TraceCorrelationId": "7420429e-a097-5000-fcf8-bab3f3683799", "ErrorCode": -2146232832, "ErrorTypeName": "Microsoft.SharePoint.SPFieldValidationException"
            }, "TraceCorrelationId": "7420429e-a097-5000-fcf8-bab3f3683799"
          }
        ]);
      }

      throw 'Invalid request';
    });
    // Full permission.
    sinon.stub(request, 'get').callsFake(async (opts) => {
      if ((opts.url as string).indexOf('_api/web/effectivebasepermissions') > -1) {
        return {
          High: 2147483647,
          Low: 4294967295
        };
      }

      throw 'Invalid request';
    });

    await assert.rejects(command.action(logger, {
      options: commandOptionsSchema.parse({
        title: "subsite",
        url: "subsite",
        parentWebUrl: "https://contoso.sharepoint.com",
        webTemplate: "STS#0",
        inheritNavigation: true,
        locale: 1033,
        debug: true
      })
    } as any), new CommandError('An error has occurred.'));
  });

  it('correctly handles the createweb call error', async () => {
    sinon.stub(request, 'post').callsFake(async (opts) => {
      if ((opts.url as string).indexOf('_api/web/webinfos/add') > -1) {
        throw {
          error: {
            "odata.error": {
              "code": "-2147024713, Microsoft.SharePoint.SPException",
              "message": {
                "lang": "en-US",
                "value": "The Web site address \"/sites/test/subsite\" is already in use."
              }
            }
          }
        };
      }

      throw 'Invalid request';
    });

    await assert.rejects(command.action(logger, {
      options: commandOptionsSchema.parse({
        title: "subsite",
        url: "subsite",
        parentWebUrl: "https://contoso.sharepoint.com/sites/test",
        webTemplate: "STS#0",
        inheritNavigation: true,
        locale: 1033,
        debug: true
      })
    } as any), new CommandError("The Web site address \"/sites/test/subsite\" is already in use."));
  });

  it('creates web and handles the effectivebasepermission call error', async () => {
    sinon.stub(request, 'post').callsFake(async (opts) => {
      if ((opts.url as string).indexOf('_api/web/webinfos/add') > -1) {
        return {
          Configuration: 0,
          Created: "2018-01-24T18:24:20",
          Description: "subsite",
          Id: "08385b9a-8d5f-4ee9-ac98-bf6984c1856b",
          Language: 1033,
          LastItemModifiedDate: "2018-01-24T18:24:27Z",
          LastItemUserModifiedDate: "2018-01-24T18:24:27Z",
          ServerRelativeUrl: "/subsite",
          Title: "subsite",
          WebTemplate: "STS",
          WebTemplateId: 0
        };
      }

      throw 'Invalid request';
    });
    sinon.stub(request, 'get').callsFake(async (opts) => {
      if ((opts.url as string).indexOf('_api/web/effectivebasepermissions') > -1) {
        throw {
          error: {
            "odata.error": {
              "code": "-2147024713, Microsoft.SharePoint.SPException",
              "message": {
                "lang": "en-US",
                "value": "An error has occurred."
              }
            }
          }
        };
      }

      return 'abc';
    });

    await assert.rejects(command.action(logger, {
      options: commandOptionsSchema.parse({
        title: "subsite",
        url: "subsite",
        parentWebUrl: "https://contoso.sharepoint.com",
        webTemplate: "STS#0",
        inheritNavigation: true,
        locale: 1033,
        debug: true
      })
    } as any), new CommandError('An error has occurred.'));
  });

  it('correctly handles the parentweb contextinfo call error', async () => {
    sinonUtil.restore(spo.getRequestDigest);
    sinon.stub(spo, 'getRequestDigest').rejects({ error: { 'odata.error': { message: { value: 'An error has occurred' } } } });

    await assert.rejects(command.action(logger, {
      options: commandOptionsSchema.parse({
        title: "subsite",
        url: "subsite",
        parentWebUrl: "https://contoso.sharepoint.com",
        webTemplate: "STS#0",
        inheritNavigation: true,
        locale: 1033,
        debug: true
      })
    } as any), new CommandError('An error has occurred'));
  });

  it('correctly handles generic API error', async () => {
    sinonUtil.restore(spo.getRequestDigest);
    sinon.stub(spo, 'getRequestDigest').rejects(new Error('An error has occurred'));

    await assert.rejects(command.action(logger, {
      options: commandOptionsSchema.parse({
        title: "subsite",
        url: "subsite",
        parentWebUrl: "https://contoso.sharepoint.com",
        webTemplate: "STS#0",
        inheritNavigation: true,
        locale: 1033,
        debug: true
      })
    } as any), new CommandError('An error has occurred'));
  });

  it('passes validation if all required options are specified', () => {
    const actual = commandOptionsSchema.safeParse({
      title: "subsite", url: "subsite",
      parentWebUrl: "https://contoso.sharepoint.com", webTemplate: "STS#0"
    });
    assert.strictEqual(actual.success, true);
  });

  it('passes validation if all required options and valid locale are specified', () => {
    const actual = commandOptionsSchema.safeParse({
      title: "subsite", url: "subsite",
      parentWebUrl: "https://contoso.sharepoint.com", webTemplate: "STS#0", locale: '1033'
    });
    assert.strictEqual(actual.success, true);
  });

  it('fails validation if the parentWebUrl option not specified', () => {
    sinon.stub(cli, 'getSetting').callsFake((settingName) => {
      if (settingName === settingsNames.prompt) {
        return false;
      }

      return getDefaultSettingValue(settingName);
    });

    const actual = commandOptionsSchema.safeParse({
      title: "subsite",
      url: "subsite", webTemplate: "STS#0", locale: '1033'
    });
    assert.strictEqual(actual.success, false);
  });

  it('fails validation if the parentWebUrl option is not a valid SharePoint URL', () => {
    const actual = commandOptionsSchema.safeParse({
      title: "subsite",
      url: "subsite", webTemplate: "STS#0", locale: '1033',
      parentWebUrl: 'foo'
    });
    assert.strictEqual(actual.success, false);
    assert.strictEqual(actual.error?.issues[0].message, 'foo is not a valid SharePoint Online site URL.');
  });

  it('fails validation if the specified locale is not a number', () => {
    const actual = commandOptionsSchema.safeParse({
      title: "subsite", url: "subsite", parentWebUrl: "https://contoso.sharepoint.com", webTemplate: 'STS#0', locale: 'abc'
    });
    assert.strictEqual(actual.success, false);
    assert.strictEqual(actual.error?.issues[0].message, 'abc is not a valid locale number');
  });

  it('fails validation with unknown options', () => {
    const actual = commandOptionsSchema.safeParse({
      title: "subsite", url: "subsite", parentWebUrl: "https://contoso.sharepoint.com", webTemplate: 'STS#0', unknownOption: 'value'
    });
    assert.strictEqual(actual.success, false);
  });
});
