import { Logger } from '../../../../cli/Logger.js';
import { z } from 'zod';
import { globalOptionsZod } from '../../../../Command.js';
import request, { CliRequestOptions } from '../../../../request.js';
import { formatting } from '../../../../utils/formatting.js';
import { validation } from '../../../../utils/validation.js';
import { zod } from '../../../../utils/zod.js';
import GraphDelegatedCommand from '../../../base/GraphDelegatedCommand.js';
import commands from '../../commands.js';

const allowedStatuses = { notStarted: 'notStarted', inProgress: 'inProgress', completed: 'completed', waitingOnOthers: 'waitingOnOthers', deferred: 'deferred' } as const;
const allowedBodyContentTypes = { text: 'text', html: 'html' } as const;
const allowedImportances = { low: 'low', normal: 'normal', high: 'high' } as const;

export const options = z.strictObject({
  ...globalOptionsZod.shape,
  title: z.string().alias('t'),
  listName: z.string().optional(),
  listId: z.string().optional(),
  bodyContent: z.string().optional(),
  bodyContentType: zod.coercedEnum(allowedBodyContentTypes).optional(),
  dueDateTime: z.string().refine(val => validation.isValidISODateTime(val), {
    message: 'The value is not a valid ISO date string.'
  }).optional(),
  importance: zod.coercedEnum(allowedImportances).optional(),
  reminderDateTime: z.string().refine(val => validation.isValidISODateTime(val), {
    message: 'The value is not a valid ISO date string.'
  }).optional(),
  categories: z.string().optional(),
  completedDateTime: z.string().refine(val => validation.isValidISODateTime(val), {
    message: 'The value is not a valid datetime.'
  }).optional(),
  startDateTime: z.string().refine(val => validation.isValidISODateTime(val), {
    message: 'The value is not a valid datetime.'
  }).optional(),
  status: zod.coercedEnum(allowedStatuses).optional()
});

declare type Options = z.infer<typeof options>;

interface CommandArgs {
  options: Options;
}

class TodoTaskAddCommand extends GraphDelegatedCommand {
  public get name(): string {
    return commands.TASK_ADD;
  }

  public get description(): string {
    return 'Adds a task to a Microsoft To Do list';
  }

  public get schema(): z.ZodType | undefined {
    return options;
  }

  public getRefinedSchema(schema: typeof options): z.ZodType | undefined {
    return schema.refine(opts => [opts.listId, opts.listName].filter(x => x !== undefined).length === 1, {
      message: `Specify either 'listId' or 'listName', but not both.`,
      params: { customCode: 'optionSet', options: ['listId', 'listName'] }
    }).refine(opts => !opts.completedDateTime || opts.status === 'completed', {
      message: 'The completedDateTime option can only be used when the status option is set to completed.',
      path: ['completedDateTime']
    });
  }

  public async commandAction(logger: Logger, args: CommandArgs): Promise<void> {
    const endpoint: string = `${this.resource}/v1.0`;

    try {
      const listId: string = await this.getTodoListId(args);

      const status = args.options.status;

      const requestOptions: CliRequestOptions = {
        url: `${endpoint}/me/todo/lists/${listId}/tasks`,
        headers: {
          accept: 'application/json;odata.metadata=none',
          'Content-Type': 'application/json'
        },
        data: {
          title: args.options.title,
          body: {
            content: args.options.bodyContent,
            contentType: args.options.bodyContentType || 'text'
          },
          importance: args.options.importance,
          dueDateTime: this.getDateTimeTimeZone(args.options.dueDateTime),
          reminderDateTime: this.getDateTimeTimeZone(args.options.reminderDateTime),
          categories: args.options.categories?.split(','),
          completedDateTime: this.getDateTimeTimeZone(args.options.completedDateTime),
          startDateTime: this.getDateTimeTimeZone(args.options.startDateTime),
          status: status
        },
        responseType: 'json'
      };

      const res = await request.post<any>(requestOptions);
      await logger.log(res);
    }
    catch (err: any) {
      this.handleRejectedODataJsonPromise(err);
    }
  }

  private getDateTimeTimeZone(dateTime: string | undefined): { dateTime: string, timeZone: string } | undefined {
    if (!dateTime) {
      return undefined;
    }

    return {
      dateTime: dateTime,
      timeZone: 'Etc/GMT'
    };
  }

  private async getTodoListId(args: CommandArgs): Promise<string> {
    if (args.options.listId) {
      return args.options.listId;
    }

    const requestOptions: any = {
      url: `${this.resource}/v1.0/me/todo/lists?$filter=displayName eq '${formatting.encodeQueryParameter(args.options.listName!)}'`,
      headers: {
        accept: 'application/json;odata.metadata=none'
      },
      responseType: 'json'
    };

    const response: any = await request.get<{ value: [{ id: string }] }>(requestOptions);
    const taskList: { id: string } | undefined = response.value[0];

    if (!taskList) {
      throw `The specified task list does not exist`;
    }

    return taskList.id;
  }
}

export default new TodoTaskAddCommand();