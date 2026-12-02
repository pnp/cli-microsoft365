import { z } from 'zod';
import { cli } from '../../../../cli/cli.js';
import { Logger } from '../../../../cli/Logger.js';
import { globalOptionsZod } from '../../../../Command.js';
import { drive } from '../../../../utils/drive.js';
import { formatting } from '../../../../utils/formatting.js';
import { odata } from '../../../../utils/odata.js';
import { spo } from '../../../../utils/spo.js';
import { urlUtil } from '../../../../utils/urlUtil.js';
import { validation } from '../../../../utils/validation.js';
import request, { CliRequestOptions } from '../../../../request.js';
import SpoCommand from '../../../base/SpoCommand.js';
import commands from '../../commands.js';
import { Drive } from '@microsoft/microsoft-graph-types';

const allowedScopes = ['anonymous', 'users', 'organization'] as const;
const allowedLinkTypes = ['view', 'edit', 'review', 'embed'] as const;

export const options = z.strictObject({
  ...globalOptionsZod.shape,
  webUrl: z.string()
    .refine(url => validation.isValidSharePointUrl(url) === true, {
      error: e => `'${e.input}' is not a valid SharePoint Online site URL.`
    })
    .alias('u'),
  listId: z.uuid().optional().alias('i'),
  listTitle: z.string().optional().alias('t'),
  listUrl: z.string().optional(),
  scope: z.enum(allowedScopes, {
    error: e => `'${e.input}' is not a valid scope. Allowed values are: ${allowedScopes.join(', ')}`
  }).optional().alias('s'),
  linkType: z.enum(allowedLinkTypes, {
    error: e => `'${e.input}' is not a valid link type. Allowed values are: ${allowedLinkTypes.join(', ')}`
  }).optional()
});

declare type Options = z.infer<typeof options>;

interface CommandArgs {
  options: Options;
}

interface DriveItemFile {
  id: string;
  name: string;
  webUrl: string;
  parentReference?: { path?: string };
  file?: object;
}

class SpoListSharingLinkListCommand extends SpoCommand {
  public get name(): string {
    return commands.LIST_SHARINGLINK_LIST;
  }

  public get description(): string {
    return 'Lists all sharing links across a SharePoint document library';
  }

  public defaultProperties(): string[] | undefined {
    return ['itemName', 'path', 'scope', 'type', 'webUrl'];
  }

  public get schema(): z.ZodType | undefined {
    return options;
  }

  public getRefinedSchema(schema: typeof options): z.ZodObject<any> | undefined {
    return schema
      .refine(opts => [opts.listId, opts.listTitle, opts.listUrl].filter(o => o !== undefined).length === 1, {
        error: 'Use one of the following options: listId, listTitle, listUrl.',
        params: {
          customCode: 'optionSet',
          options: ['listId', 'listTitle', 'listUrl']
        }
      });
  }

  public async commandAction(logger: Logger, args: CommandArgs): Promise<void> {
    if (this.verbose) {
      await logger.logToStderr(`Retrieving sharing links for list '${args.options.listId || args.options.listTitle || args.options.listUrl}'...`);
    }

    try {
      const rootFolderUrl = await this.getListRootFolderUrl(args.options);
      const absoluteListUrl = urlUtil.getAbsoluteUrl(args.options.webUrl, rootFolderUrl);

      if (this.verbose) {
        await logger.logToStderr('Retrieving drive information...');
      }

      const siteId = await spo.getSiteIdByMSGraph(args.options.webUrl);
      const driveDetails: Drive = await drive.getDriveByUrl(siteId, new URL(absoluteListUrl), logger, args.options.verbose);

      if (this.verbose) {
        await logger.logToStderr('Enumerating drive items...');
      }

      const allItems = await odata.getAllItems<DriveItemFile>(
        `https://graph.microsoft.com/v1.0/drives/${driveDetails.id}/root/delta?$select=id,name,webUrl,parentReference,file`
      );

      // Delta also returns the root folder itself (no `file` property); keep only file items
      const fileItems = allItems.filter(item => item.file !== undefined);

      if (this.verbose) {
        await logger.logToStderr(`Found ${fileItems.length} file(s). Retrieving sharing links...`);
      }

      const results: any[] = [];

      for (const item of fileItems) {
        let permUrl = `https://graph.microsoft.com/v1.0/drives/${driveDetails.id}/items/${item.id}/permissions?$filter=Link ne null`;
        if (args.options.scope) {
          permUrl += ` and Link/Scope eq '${args.options.scope}'`;
        }

        const permissions = await odata.getAllItems<any>(permUrl);

        for (const perm of permissions) {
          if (args.options.linkType && perm.link?.type !== args.options.linkType) {
            continue;
          }

          // Build the server-relative path from the drive item webUrl
          const itemWebUrl = new URL(item.webUrl);
          const serverRelativePath = itemWebUrl.pathname;

          results.push({
            itemName: item.name,
            path: serverRelativePath,
            ...perm
          });
        }
      }

      if (!args.options.output || !cli.shouldTrimOutput(args.options.output)) {
        await logger.log(results);
      }
      else {
        await logger.log(results.map(r => ({
          itemName: r.itemName,
          path: r.path,
          scope: r.link?.scope ?? '',
          type: r.link?.type ?? '',
          webUrl: r.link?.webUrl ?? ''
        })));
      }
    }
    catch (err: any) {
      this.handleRejectedODataJsonPromise(err);
    }
  }

  private async getListRootFolderUrl(opts: Options): Promise<string> {
    let requestUrl = `${opts.webUrl}/_api/web/`;

    if (opts.listId) {
      requestUrl += `lists('${formatting.encodeQueryParameter(opts.listId)}')`;
    }
    else if (opts.listTitle) {
      requestUrl += `lists/getByTitle('${formatting.encodeQueryParameter(opts.listTitle)}')`;
    }
    else if (opts.listUrl) {
      const serverRelativeUrl = urlUtil.getServerRelativePath(opts.webUrl, opts.listUrl);
      requestUrl += `GetList('${formatting.encodeQueryParameter(serverRelativeUrl)}')`;
    }

    requestUrl += '?$expand=RootFolder&$select=RootFolder/ServerRelativeUrl';

    const requestOptions: CliRequestOptions = {
      url: requestUrl,
      headers: { accept: 'application/json;odata=nometadata' },
      responseType: 'json'
    };

    const response = await request.get<{ RootFolder: { ServerRelativeUrl: string } }>(requestOptions);
    return response.RootFolder.ServerRelativeUrl;
  }
}

export default new SpoListSharingLinkListCommand();
