import { z } from 'zod';
import { Logger } from '../../../../cli/Logger.js';
import { globalOptionsZod } from '../../../../Command.js';
import { odata } from '../../../../utils/odata.js';
import { validation } from '../../../../utils/validation.js';
import SpoCommand from '../../../base/SpoCommand.js';
import commands from '../../commands.js';

const accessRequestStatuses = {
  approved: 1,
  declined: 3,
  pending: 0
} as const;

type AccessRequestState = keyof typeof accessRequestStatuses;

export const options = z.strictObject({
  ...globalOptionsZod.shape,
  siteUrl: z.string()
    .refine(url => validation.isValidSharePointUrl(url) === true, {
      error: e => `'${e.input}' is not a valid SharePoint Online site URL.`
    }).alias('u'),
  state: z.enum(Object.keys(accessRequestStatuses) as [AccessRequestState, ...AccessRequestState[]]).optional()
});

declare type Options = z.infer<typeof options>;

interface CommandArgs {
  options: Options;
}

interface AccessRequestItem {
  Id: number;
  Title: string | null;
  RequestDate: string;
  Status: number;
  PermissionLevelRequested: number;
  PermissionType: string | null;
  IsInvitation: boolean;
  Conversation: string | null;
  RequestedObjectUrl: string | null;
  RequestedObjectTitle: string | null;
  RequestedByDisplayName: string | null;
  RequestedForDisplayName: string | null;
  statusLabel?: string;
}

class SpoSiteAccessRequestListCommand extends SpoCommand {
  public get name(): string {
    return commands.SITE_ACCESSREQUEST_LIST;
  }

  public get description(): string {
    return 'Lists all access requests for a specific site';
  }

  public defaultProperties(): string[] | undefined {
    return ['Id', 'RequestDate', 'RequestedForDisplayName', 'PermissionLevelRequested', 'statusLabel'];
  }

  public get schema(): z.ZodType | undefined {
    return options;
  }

  public async commandAction(logger: Logger, args: CommandArgs): Promise<void> {
    try {
      if (this.verbose) {
        await logger.logToStderr(`Listing access requests for site '${args.options.siteUrl}'...`);
      }

      let requestUrl = `${args.options.siteUrl}/_api/web/AccessRequestsList/Items?$select=*,Status,RequestedForDisplayName`;

      if (args.options.state) {
        requestUrl += `&$filter=Status eq ${accessRequestStatuses[args.options.state]}`;
      }

      const items = await odata.getAllItems<AccessRequestItem>(requestUrl)
        .catch((err: any) => {
          if (this.isMissingAccessRequestsListError(err)) {
            return [] as AccessRequestItem[];
          }
          throw err;
        });

      const result = items.map(item => ({
        ...item,
        statusLabel: this.getStatusLabel(item.Status)
      }));

      await logger.log(result);
    }
    catch (err: any) {
      this.handleRejectedODataJsonPromise(err);
    }
  }

  private getStatusLabel(status: number): string {
    return (Object.keys(accessRequestStatuses) as AccessRequestState[])
      .find(state => accessRequestStatuses[state] === status) ?? 'unknown';
  }

  // The access requests list is only created after the first access request
  // has been made, so a missing list means there are no access requests.
  private isMissingAccessRequestsListError(err: any): boolean {
    const error = err?.error?.['odata.error'] ?? err?.error?.error;
    const code: string = error?.code ?? '';
    const message: string = typeof error?.message === 'string' ? error.message : error?.message?.value ?? '';

    return code.includes('ResourceNotFoundException') ||
      (message.includes('Cannot invoke method or retrieve property from null object') && message.includes('AccessRequestsList'));
  }
}

export default new SpoSiteAccessRequestListCommand();
