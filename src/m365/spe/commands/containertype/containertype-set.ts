import { z } from 'zod';
import { globalOptionsZod } from '../../../../Command.js';
import { Logger } from '../../../../cli/Logger.js';
import request, { CliRequestOptions } from '../../../../request.js';
import { spe, SpeContainerType } from '../../../../utils/spe.js';
import { validation } from '../../../../utils/validation.js';
import GraphDelegatedCommand from '../../../base/GraphDelegatedCommand.js';
import commands from '../../commands.js';

const consumingTenantOverridablesOptions = ['urlTemplate', 'isDiscoverabilityEnabled', 'isSearchEnabled', 'isItemVersioningEnabled', 'itemMajorVersionLimit', 'maxStoragePerContainerInBytes'];

export const options = z.strictObject({
  ...globalOptionsZod.shape,
  id: z.guid().optional().alias('i'),
  name: z.string().optional().alias('n'),
  newName: z.string().optional(),
  urlTemplate: z.string().optional(),
  isDiscoverabilityEnabled: z.boolean().optional(),
  isSearchEnabled: z.boolean().optional(),
  isItemVersioningEnabled: z.boolean().optional(),
  itemMajorVersionLimit: z.number()
    .refine(n => validation.isValidPositiveInteger(n), {
      error: e => `'${e.input}' is not a valid positive integer.`
    }).optional(),
  isSharingRestricted: z.boolean().optional(),
  sharingCapability: z.enum(['disabled', 'externalUserSharingOnly', 'externalUserAndGuestSharing', 'existingExternalUserSharingOnly']).optional(),
  consumingTenantOverridables: z.string()
    .refine(values => values.split(',').every(v => consumingTenantOverridablesOptions.includes(v.trim())), {
      error: e => `'${e.input}' is not a valid value. Valid options are: ${consumingTenantOverridablesOptions.join(', ')}.`
    }).optional()
});

declare type Options = z.infer<typeof options>;

interface CommandArgs {
  options: Options;
}

class SpeContainerTypeSetCommand extends GraphDelegatedCommand {
  public get name(): string {
    return commands.CONTAINERTYPE_SET;
  }

  public get description(): string {
    return 'Updates a SharePoint Embedded container type';
  }

  public get schema(): z.ZodType {
    return options;
  }

  public getRefinedSchema(schema: typeof options): z.ZodObject<any> | undefined {
    return schema
      .refine(options => [options.id, options.name].filter(o => o !== undefined).length === 1, {
        error: 'Use one of the following options: id or name.',
        params: {
          customCode: 'optionSet',
          options: ['id', 'name']
        }
      })
      .refine(options => [options.newName, options.urlTemplate, options.isDiscoverabilityEnabled, options.isSearchEnabled, options.isItemVersioningEnabled, options.itemMajorVersionLimit, options.isSharingRestricted, options.sharingCapability, options.consumingTenantOverridables].some(o => o !== undefined), {
        error: 'Specify at least one of newName, urlTemplate, isDiscoverabilityEnabled, isSearchEnabled, isItemVersioningEnabled, itemMajorVersionLimit, isSharingRestricted, sharingCapability, or consumingTenantOverridables.'
      })
      .refine(options => !options.itemMajorVersionLimit || options.isItemVersioningEnabled !== false, {
        error: 'Cannot set itemMajorVersionLimit when isItemVersioningEnabled is false.'
      });
  }

  public async commandAction(logger: Logger, args: CommandArgs): Promise<void> {
    try {
      const { id, name, newName, consumingTenantOverridables } = args.options;

      if (this.verbose) {
        await logger.logToStderr(`Updating container type '${id ?? name}'...`);
      }

      const containerTypeId = id ?? await spe.getContainerTypeIdByName(name!);
      const settings = {
        urlTemplate: args.options.urlTemplate,
        isDiscoverabilityEnabled: args.options.isDiscoverabilityEnabled,
        isSearchEnabled: args.options.isSearchEnabled,
        isItemVersioningEnabled: args.options.isItemVersioningEnabled,
        itemMajorVersionLimit: args.options.itemMajorVersionLimit,
        isSharingRestricted: args.options.isSharingRestricted,
        sharingCapability: args.options.sharingCapability,
        consumingTenantOverridables: consumingTenantOverridables?.split(',').map(s => s.trim()).join(',')
      };

      const requestOptions: CliRequestOptions = {
        url: `${this.resource}/v1.0/storage/fileStorage/containerTypes/${containerTypeId}`,
        headers: {
          accept: 'application/json;odata.metadata=none'
        },
        responseType: 'json',
        data: {
          name: newName,
          settings: Object.values(settings).some(value => value !== undefined) ? settings : undefined,
          // The update fails unless this is the current ETag of the container type
          etag: await this.getETag(containerTypeId, logger)
        }
      };

      const containerType = await request.patch<SpeContainerType>(requestOptions);
      await logger.log(containerType);
    }
    catch (err: any) {
      this.handleRejectedODataJsonPromise(err);
    }
  }

  private async getETag(containerTypeId: string, logger: Logger): Promise<string> {
    if (this.verbose) {
      await logger.logToStderr(`Retrieving the ETag of container type '${containerTypeId}'...`);
    }

    const requestOptions: CliRequestOptions = {
      url: `${this.resource}/v1.0/storage/fileStorage/containerTypes/${containerTypeId}`,
      headers: {
        accept: 'application/json;odata.metadata=none'
      },
      responseType: 'json'
    };

    const containerType = await request.get<SpeContainerType>(requestOptions);
    return containerType.etag;
  }
}

export default new SpeContainerTypeSetCommand();
