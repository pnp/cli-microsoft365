import { cli } from "../cli/cli.js";
import request, { CliRequestOptions } from "../request.js";
import { formatting } from "./formatting.js";
import { odata } from "./odata.js";

const powerPlatformResource = 'https://api.bap.microsoft.com';

export interface PowerPageWebsite {
  id: string,
  name: string,
  createdOn: string,
  templateName: string,
  websiteUrl: string,
  tenantId: string,
  dataverseInstanceUrl: string,
  environmentName: string,
  environmentId: string,
  dataverseOrganizationId: string,
  selectedBaseLanguage: number,
  customHostNames: Array<string>,
  websiteRecordId: string,
  subdomain: string,
  packageInstallStatus: string,
  type: string,
  trialExpiringInDays: number,
  suspendedWebsiteDeletingInDays: number,
  packageVersion: string,
  isEarlyUpgradeEnabled: boolean,
  isCustomErrorEnabled: boolean,
  applicationUserAadAppId: string,
  ownerId: string,
  status: string,
  siteVisibility: string,
  dataModel: string
}

export const powerPlatform = {
  async getDynamicsInstanceApiUrl(environment: string, asAdmin?: boolean): Promise<string> {
    let url: string;
    if (asAdmin) {
      url = `${powerPlatformResource}/providers/Microsoft.BusinessAppPlatform/scopes/admin/environments/${formatting.encodeQueryParameter(environment)}`;
    }
    else {
      url = `${powerPlatformResource}/providers/Microsoft.BusinessAppPlatform/environments/${formatting.encodeQueryParameter(environment)}`;
    }

    const requestOptions: CliRequestOptions = {
      url: `${url}?api-version=2020-10-01&$select=properties.linkedEnvironmentMetadata.instanceApiUrl`,
      headers: {
        accept: 'application/json;odata.metadata=none'
      },
      responseType: 'json'
    };

    try {
      const response = await request.get<any>(requestOptions);
      return response.properties.linkedEnvironmentMetadata.instanceApiUrl;
    }
    catch (ex: any) {
      throw Error(`The environment '${environment}' could not be retrieved. See the inner exception for more details: ${ex.message}`);
    }
  },

  async getWebsiteById(environment: string, id: string): Promise<PowerPageWebsite> {
    const requestOptions: CliRequestOptions = {
      url: `https://api.powerplatform.com/powerpages/environments/${environment}/websites/${id}?api-version=2022-03-01-preview`,
      headers: {
        accept: 'application/json;odata.metadata=none'
      },
      responseType: 'json'
    };

    try {
      const response = await request.get<PowerPageWebsite>(requestOptions);
      return response;
    }
    catch {
      throw Error(`The specified Power Page website with id '${id}' does not exist.`);
    }
  },

  async getWebsiteByName(environment: string, websiteName: string): Promise<PowerPageWebsite> {
    const response = await odata.getAllItems<PowerPageWebsite>(`https://api.powerplatform.com/powerpages/environments/${environment}/websites?api-version=2022-03-01-preview`);

    const items = response.filter(response => response.name === websiteName);

    if (items.length === 0) {
      throw Error(`The specified Power Page website '${websiteName}' does not exist.`);
    }

    if (items.length > 1) {
      const resultAsKeyValuePair = formatting.convertArrayToHashTable('websiteUrl', items);
      return cli.handleMultipleResultsFound(`Multiple Power Page websites with name '${websiteName}' found.`, resultAsKeyValuePair);
    }

    return items[0];
  },

  async getWebsiteByUrl(environment: string, url: string): Promise<PowerPageWebsite> {
    const response = await odata.getAllItems<PowerPageWebsite>(`https://api.powerplatform.com/powerpages/environments/${environment}/websites?api-version=2022-03-01-preview`);

    const items = response.filter(response => response.websiteUrl === url);

    if (items.length === 0) {
      throw Error(`The specified Power Page website with url '${url}' does not exist.`);
    }

    return items[0];
  },

  /**
   * Get a website record ID by unique name
   * Returns the powerpagesiteid of the website
   * @param dynamicsApiUrl The dynamics api url of the environment
   * @param websiteUniqueName The unique name of the Power Pages website
   */
  async getWebsiteIdByUniqueName(dynamicsApiUrl: string, websiteUniqueName: string): Promise<string> {
    const requestOptions: CliRequestOptions = {
      url: `${dynamicsApiUrl}/api/data/v9.2/powerpagesites?$filter=name eq '${websiteUniqueName}'`,
      headers: {
        accept: 'application/json;odata.metadata=none'
      },
      responseType: 'json'
    };

    const result = await request.get<{ value: any[] }>(requestOptions);

    if (result.value.length === 0) {
      throw Error(`The specified website '${websiteUniqueName}' does not exist.`);
    }

    return result.value[0].powerpagesiteid;
  },

  /**
   * Get a card by name
   * Returns a card object
   * @param dynamicsApiUrl The dynamics api url of the environment
   * @param name The name of the card
   * @param logger The logger object
   * @param verbose Set for verbose logging
   */
  async getCardByName(dynamicsApiUrl: string, name: string): Promise<any> {
    const requestOptions: CliRequestOptions = {
      url: `${dynamicsApiUrl}/api/data/v9.1/cards?$filter=name eq '${name}'`,
      headers: {
        accept: 'application/json;odata.metadata=none'
      },
      responseType: 'json'
    };

    const result = await request.get<{ value: any[] }>(requestOptions);

    if (result.value.length === 0) {
      throw Error(`The specified card '${name}' does not exist.`);
    }

    if (result.value.length > 1) {
      const resultAsKeyValuePair = formatting.convertArrayToHashTable('cardid', result.value);
      return cli.handleMultipleResultsFound(`Multiple cards with name '${name}' found.`, resultAsKeyValuePair);
    }

    return result.value[0];
  },

  /**
 * Get a solution by name
 * Returns the solution object
 * @param dynamicsApiUrl The dynamics api url of the environment
 * @param name The name of the solution
 */
  async getSolutionByName(dynamicsApiUrl: string, name: string): Promise<any> {
    const requestOptions: CliRequestOptions = {
      url: `${dynamicsApiUrl}/api/data/v9.0/solutions?$filter=isvisible eq true and uniquename eq '${name}'&$expand=publisherid($select=friendlyname)&$select=solutionid,uniquename,version,publisherid,installedon,solutionpackageversion,friendlyname,versionnumber&api-version=9.1`,
      headers: {
        accept: 'application/json;odata.metadata=none'
      },
      responseType: 'json'
    };

    const result = await request.get<{ value: any[] }>(requestOptions);

    if (result.value.length === 0) {
      throw Error(`The specified solution '${name}' does not exist.`);
    }

    if (result.value.length > 1) {
      const resultAsKeyValuePair = formatting.convertArrayToHashTable('solutionid', result.value);
      return cli.handleMultipleResultsFound(`Multiple solutions with name '${name}' found.`, resultAsKeyValuePair);
    }

    return result.value[0];
  },

  /**
   * Builds the host name of the Power Platform API endpoint for an environment
   * or tenant id. The id is lower-cased, dashes are removed and the last two
   * characters become a separate label. A prefix can be used for tenant
   * islands (e.g. 'il-').
   */
  getApiHost(id: string, type: 'environment' | 'tenant'): string {
    if (!/^[a-z0-9-]{3,}$/i.test(id)) {
      throw new Error(`'${id}' is not a valid ${type} id.`);
    }

    const normalized = id.toLowerCase().replace(/-/g, '');
    const rest = normalized.substring(0, normalized.length - 2);
    const suffix = normalized.substring(normalized.length - 2);
    const prefix = type === 'tenant' ? 'il-' : '';

    return `${prefix}${rest}.${suffix}.${type}.api.powerplatform.com`;
  }
};
