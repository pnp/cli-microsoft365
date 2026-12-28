import assert from 'assert';
import sinon from 'sinon';
import auth from '../../../../Auth.js';
import { Logger } from '../../../../cli/Logger.js';
import { CommandError } from '../../../../Command.js';
import request from '../../../../request.js';
import { telemetry } from '../../../../telemetry.js';
import { pid } from '../../../../utils/pid.js';
import { session } from '../../../../utils/session.js';
import { sinonUtil } from '../../../../utils/sinonUtil.js';
import { cli } from '../../../../cli/cli.js';
import { CommandInfo } from '../../../../cli/CommandInfo.js';
import commands from '../../commands.js';
import command, { options } from './sitedesign-list.js';

describe(commands.SITEDESIGN_LIST, () => {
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
    auth.connection.spoUrl = 'https://contoso.sharepoint.com';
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
      request.post
    ]);
  });

  after(() => {
    sinon.restore();
    auth.connection.active = false;
    auth.connection.spoUrl = undefined;
  });

  it('has correct name', () => {
    assert.strictEqual(command.name, commands.SITEDESIGN_LIST);
  });

  it('has a description', () => {
    assert.notStrictEqual(command.description, null);
  });

  it('defines correct properties for the default output', () => {
    assert.deepStrictEqual(command.defaultProperties(), ['Id', 'IsDefault', 'Title', 'Version', 'WebTemplate', 'Template']);
  });

  it('lists available site designs', async () => {
    sinon.stub(request, 'post').callsFake(async (opts) => {
      if ((opts.url as string).indexOf(`/_api/Microsoft.Sharepoint.Utilities.WebTemplateExtensions.SiteScriptUtility.GetSiteDesigns`) > -1) {
        return {
          value: [
            {
              "Description": null,
              "IsDefault": false,
              "PreviewImageAltText": null,
              "PreviewImageUrl": null,
              "SiteScriptIds": [
                "449c0c6d-5380-4df2-b84b-622e0ac8ec25"
              ],
              "Title": "Contoso REST",
              "WebTemplate": "64",
              "Id": "9b142c22-037f-4a7f-9017-e9d8c0e34b98",
              "Version": 1
            },
            {
              "Description": null,
              "IsDefault": false,
              "PreviewImageAltText": null,
              "PreviewImageUrl": null,
              "SiteScriptIds": [
                "449c0c6d-5380-4df2-b84b-622e0ac8ec24"
              ],
              "Title": "REST test",
              "WebTemplate": "64",
              "Id": "2a9f178a-4d1d-449c-9296-df509ab4702c",
              "Version": 1
            }
          ]
        };
      }

      throw 'Invalid request';
    });

    await command.action(logger, { options: commandOptionsSchema.parse({}) });
    assert(loggerLogSpy.calledWith([
      {
        "Description": null,
        "IsDefault": false,
        "PreviewImageAltText": null,
        "PreviewImageUrl": null,
        "SiteScriptIds": [
          "449c0c6d-5380-4df2-b84b-622e0ac8ec25"
        ],
        "Title": "Contoso REST",
        "WebTemplate": "64",
        "Id": "9b142c22-037f-4a7f-9017-e9d8c0e34b98",
        "Version": 1
      },
      {
        "Description": null,
        "IsDefault": false,
        "PreviewImageAltText": null,
        "PreviewImageUrl": null,
        "SiteScriptIds": [
          "449c0c6d-5380-4df2-b84b-622e0ac8ec24"
        ],
        "Title": "REST test",
        "WebTemplate": "64",
        "Id": "2a9f178a-4d1d-449c-9296-df509ab4702c",
        "Version": 1
      }
    ]));
  });

  it('lists available site designs (debug)', async () => {
    sinon.stub(request, 'post').callsFake(async (opts) => {
      if ((opts.url as string).indexOf(`/_api/Microsoft.Sharepoint.Utilities.WebTemplateExtensions.SiteScriptUtility.GetSiteDesigns`) > -1) {
        return {
          value: [
            {
              "Description": null,
              "IsDefault": false,
              "PreviewImageAltText": null,
              "PreviewImageUrl": null,
              "SiteScriptIds": [
                "449c0c6d-5380-4df2-b84b-622e0ac8ec25"
              ],
              "Title": "Contoso REST",
              "WebTemplate": "64",
              "Id": "9b142c22-037f-4a7f-9017-e9d8c0e34b98",
              "Version": 1
            },
            {
              "Description": null,
              "IsDefault": false,
              "PreviewImageAltText": null,
              "PreviewImageUrl": null,
              "SiteScriptIds": [
                "449c0c6d-5380-4df2-b84b-622e0ac8ec24"
              ],
              "Title": "REST test",
              "WebTemplate": "64",
              "Id": "2a9f178a-4d1d-449c-9296-df509ab4702c",
              "Version": 1
            }
          ]
        };
      }

      throw 'Invalid request';
    });

    await command.action(logger, { options: commandOptionsSchema.parse({ debug: true }) });
    assert(loggerLogSpy.calledWith([
      {
        "Description": null,
        "IsDefault": false,
        "PreviewImageAltText": null,
        "PreviewImageUrl": null,
        "SiteScriptIds": [
          "449c0c6d-5380-4df2-b84b-622e0ac8ec25"
        ],
        "Title": "Contoso REST",
        "WebTemplate": "64",
        "Id": "9b142c22-037f-4a7f-9017-e9d8c0e34b98",
        "Version": 1
      },
      {
        "Description": null,
        "IsDefault": false,
        "PreviewImageAltText": null,
        "PreviewImageUrl": null,
        "SiteScriptIds": [
          "449c0c6d-5380-4df2-b84b-622e0ac8ec24"
        ],
        "Title": "REST test",
        "WebTemplate": "64",
        "Id": "2a9f178a-4d1d-449c-9296-df509ab4702c",
        "Version": 1
      }
    ]));
  });

  it('lists available site designs with all properties for JSON output', async () => {
    sinon.stub(request, 'post').callsFake(async (opts) => {
      if ((opts.url as string).indexOf(`/_api/Microsoft.Sharepoint.Utilities.WebTemplateExtensions.SiteScriptUtility.GetSiteDesigns`) > -1) {
        return {
          value: [
            {
              "Description": null,
              "IsDefault": false,
              "PreviewImageAltText": null,
              "PreviewImageUrl": null,
              "SiteScriptIds": [
                "449c0c6d-5380-4df2-b84b-622e0ac8ec25"
              ],
              "Title": "Contoso REST",
              "WebTemplate": "64",
              "Id": "9b142c22-037f-4a7f-9017-e9d8c0e34b98",
              "Version": 1
            },
            {
              "Description": null,
              "IsDefault": false,
              "PreviewImageAltText": null,
              "PreviewImageUrl": null,
              "SiteScriptIds": [
                "449c0c6d-5380-4df2-b84b-622e0ac8ec24"
              ],
              "Title": "REST test",
              "WebTemplate": "64",
              "Id": "2a9f178a-4d1d-449c-9296-df509ab4702c",
              "Version": 1
            }
          ]
        };
      }

      throw 'Invalid request';
    });

    await command.action(logger, { options: commandOptionsSchema.parse({ output: 'json' }) });
    assert(loggerLogSpy.calledWith([
      {
        "Description": null,
        "IsDefault": false,
        "PreviewImageAltText": null,
        "PreviewImageUrl": null,
        "SiteScriptIds": [
          "449c0c6d-5380-4df2-b84b-622e0ac8ec25"
        ],
        "Title": "Contoso REST",
        "WebTemplate": "64",
        "Id": "9b142c22-037f-4a7f-9017-e9d8c0e34b98",
        "Version": 1
      },
      {
        "Description": null,
        "IsDefault": false,
        "PreviewImageAltText": null,
        "PreviewImageUrl": null,
        "SiteScriptIds": [
          "449c0c6d-5380-4df2-b84b-622e0ac8ec24"
        ],
        "Title": "REST test",
        "WebTemplate": "64",
        "Id": "2a9f178a-4d1d-449c-9296-df509ab4702c",
        "Version": 1
      }
    ]));
  });

  it('correctly handles OData error when retrieving available site designs', async () => {
    sinon.stub(request, 'post').rejects({ error: { 'odata.error': { message: { value: 'An error has occurred' } } } });

    await assert.rejects(command.action(logger, { options: commandOptionsSchema.parse({}) }), new CommandError('An error has occurred'));
  });

  it('passes validation with no options', () => {
    const actual = commandOptionsSchema.safeParse({});
    assert.strictEqual(actual.success, true);
  });

  it('fails validation with unknown options', () => {
    const actual = commandOptionsSchema.safeParse({ unknownOption: 'value' });
    assert.strictEqual(actual.success, false);
  });

  it('lists built-in Microsoft site designs and enriches them with the matching template name', async () => {
    sinon.stub(request, 'post').callsFake(async (opts) => {
      if ((opts.url as string).indexOf(`/_api/Microsoft.Sharepoint.Utilities.WebTemplateExtensions.SiteScriptUtility.GetSiteDesigns`) > -1 &&
        JSON.stringify(opts.data) === JSON.stringify({ store: 1 })) {
        return {
          value: [
            {
              "Title": "Event",
              "Id": "3d5ef50b-88a0-42a7-9fb2-8036009f6f42"
            },
            {
              "Title": "Department",
              "Id": "73495f08-0140-499b-8927-dd26a546f26a"
            }
          ]
        };
      }

      throw 'Invalid request';
    });

    await command.action(logger, { options: commandOptionsSchema.parse({ builtIn: true }) });
    assert(loggerLogSpy.calledWith([
      {
        "Title": "Event",
        "Id": "3d5ef50b-88a0-42a7-9fb2-8036009f6f42",
        "Template": "Event"
      },
      {
        "Title": "Department",
        "Id": "73495f08-0140-499b-8927-dd26a546f26a",
        "Template": "Department"
      }
    ]));
  });

  it('passes validation with builtIn', () => {
    const actual = commandOptionsSchema.safeParse({ builtIn: true });
    assert.strictEqual(actual.success, true);
  });
});
