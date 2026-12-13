import { z } from 'zod';
import { Logger } from '../../../../cli/Logger.js';
import { globalOptionsZod } from '../../../../Command.js';
import request from '../../../../request.js';
import { spo } from '../../../../utils/spo.js';
import SpoCommand from '../../../base/SpoCommand.js';
import commands from '../../commands.js';
import { SiteDesign } from './SiteDesign.js';
import { getBuiltInSiteDesignTemplateName } from './BuiltInSiteDesigns.js';

export const options = z.strictObject({
  ...globalOptionsZod.shape,
  builtIn: z.boolean().optional().alias('b')
});

declare type Options = z.infer<typeof options>;

interface CommandArgs {
  options: Options;
}

class SpoSiteDesignListCommand extends SpoCommand {
  public get name(): string {
    return commands.SITEDESIGN_LIST;
  }

  public get description(): string {
    return 'Lists available site designs for creating modern sites';
  }

  public get schema(): z.ZodType | undefined {
    return options;
  }

  public defaultProperties(): string[] | undefined {
    return ['Id', 'IsDefault', 'Title', 'Version', 'WebTemplate', 'Template'];
  }

  public async commandAction(logger: Logger, args: CommandArgs): Promise<void> {
    try {
      const spoUrl: string = await spo.getSpoUrl(logger, this.debug);
      const requestOptions: any = {
        url: `${spoUrl}/_api/Microsoft.Sharepoint.Utilities.WebTemplateExtensions.SiteScriptUtility.GetSiteDesigns`,
        headers: {
          accept: 'application/json;odata=nometadata'
        },
        responseType: 'json'
      };

      if (args.options.builtIn) {
        requestOptions.headers['content-type'] = 'application/json;charset=utf-8';
        requestOptions.data = { store: 1 };
      }

      const res: { value: SiteDesign[] } = await request.post(requestOptions);

      if (args.options.builtIn) {
        await logger.log(res.value.map(siteDesign => ({
          ...siteDesign,
          Template: getBuiltInSiteDesignTemplateName(siteDesign.Id)
        })));
      }
      else {
        await logger.log(res.value);
      }
    }
    catch (err: any) {
      this.handleRejectedODataJsonPromise(err);
    }
  }
}

export default new SpoSiteDesignListCommand();