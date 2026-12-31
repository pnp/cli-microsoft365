import assert from 'assert';
import sinon from 'sinon';
import auth from '../../../../Auth.js';
import { cli } from '../../../../cli/cli.js';
import { CommandInfo } from '../../../../cli/CommandInfo.js';
import { Logger } from '../../../../cli/Logger.js';
import { CommandError } from '../../../../Command.js';
import request from '../../../../request.js';
import { telemetry } from '../../../../telemetry.js';
import { accessToken } from '../../../../utils/accessToken.js';
import { pid } from '../../../../utils/pid.js';
import { session } from '../../../../utils/session.js';
import { sinonUtil } from '../../../../utils/sinonUtil.js';
import { spe } from '../../../../utils/spe.js';
import commands from '../../commands.js';
import command, { options } from './containertype-set.js';

describe(commands.CONTAINERTYPE_SET, () => {
  let log: string[];
  let logger: Logger;
  let loggerLogSpy: sinon.SinonSpy;
  let patchStub: sinon.SinonStub;
  let getStub: sinon.SinonStub;
  let commandInfo: CommandInfo;
  let commandOptionsSchema: typeof options;

  const containerTypeId = 'de988700-d700-020e-0a00-0831f3042f00';
  const containerTypeName = 'Contoso CT';
  const containerTypeUrl = `https://graph.microsoft.com/v1.0/storage/fileStorage/containerTypes/${containerTypeId}`;
  const urlTemplate = 'https://app.contoso.com/redirect?tenant={tenant-id}&drive={drive-id}&folder={folder-id}&item={item-id}';

  const containerType = {
    id: containerTypeId,
    name: containerTypeName,
    owningAppId: '11335700-9a00-4c00-84dd-0c210f203f00',
    billingClassification: 'trial',
    billingStatus: 'valid',
    createdDateTime: '01/20/2025',
    expirationDateTime: '02/20/2025',
    etag: 'RVRhZw==',
    settings: {
      urlTemplate: '',
      isDiscoverabilityEnabled: true,
      isSearchEnabled: true,
      isItemVersioningEnabled: true,
      itemMajorVersionLimit: 50,
      maxStoragePerContainerInBytes: 104857600,
      isSharingRestricted: false,
      consumingTenantOverridables: ''
    }
  };
  const updatedContainerType = { ...containerType, name: 'Contoso CT Updated', etag: 'RVRhZyArIDE=' };

  before(() => {
    sinon.stub(auth, 'restoreAuth').resolves();
    sinon.stub(telemetry, 'trackEvent').resolves();
    sinon.stub(pid, 'getProcessName').returns('');
    sinon.stub(session, 'getId').returns('');
    sinon.stub(accessToken, 'assertAccessTokenType').withArgs('delegated').resolves();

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

    getStub = sinon.stub(request, 'get').callsFake(async (opts) => {
      if (opts.url === containerTypeUrl) {
        return containerType;
      }

      throw 'Invalid request: ' + opts.url;
    });
    patchStub = sinon.stub(request, 'patch').callsFake(async (opts) => {
      if (opts.url === containerTypeUrl) {
        return updatedContainerType;
      }

      throw 'Invalid request: ' + opts.url;
    });
  });

  afterEach(() => {
    sinonUtil.restore([
      request.get,
      request.patch,
      spe.getContainerTypeIdByName
    ]);
  });

  after(() => {
    sinon.restore();
    auth.connection.active = false;
  });

  // Undefined properties are not sent, so compare what goes over the wire
  const getRequestBody = (): any => JSON.parse(JSON.stringify(patchStub.firstCall.args[0].data));

  it('has correct name', () => {
    assert.strictEqual(command.name, commands.CONTAINERTYPE_SET);
  });

  it('has a description', () => {
    assert.notStrictEqual(command.description, null);
  });

  it('fails validation if neither id nor name is specified', () => {
    const actual = commandOptionsSchema.safeParse({ newName: 'New name' });
    assert.strictEqual(actual.success, false);
  });

  it('fails validation if both id and name are specified', () => {
    const actual = commandOptionsSchema.safeParse({ id: containerTypeId, name: containerTypeName, newName: 'New name' });
    assert.strictEqual(actual.success, false);
  });

  it('fails validation if id is not a valid GUID', () => {
    const actual = commandOptionsSchema.safeParse({ id: 'invalid', newName: 'New name' });
    assert.strictEqual(actual.success, false);
  });

  it('fails validation if there is nothing to update', () => {
    const actual = commandOptionsSchema.safeParse({ id: containerTypeId });
    assert.strictEqual(actual.success, false);
    assert.strictEqual(actual.error?.issues[0].message, 'Specify at least one of newName, urlTemplate, isDiscoverabilityEnabled, isSearchEnabled, isItemVersioningEnabled, itemMajorVersionLimit, isSharingRestricted, sharingCapability, or consumingTenantOverridables.');
  });

  it('fails validation if itemMajorVersionLimit is not a positive integer', () => {
    for (const itemMajorVersionLimit of [-1, 0, 1.5]) {
      const actual = commandOptionsSchema.safeParse({ id: containerTypeId, itemMajorVersionLimit });
      assert.strictEqual(actual.success, false);
      assert.strictEqual(actual.error?.issues[0].message, `'${itemMajorVersionLimit}' is not a valid positive integer.`);
    }
  });

  it('fails validation if itemMajorVersionLimit is specified and isItemVersioningEnabled is false', () => {
    const actual = commandOptionsSchema.safeParse({ id: containerTypeId, itemMajorVersionLimit: 10, isItemVersioningEnabled: false });
    assert.strictEqual(actual.success, false);
    assert.strictEqual(actual.error?.issues[0].message, 'Cannot set itemMajorVersionLimit when isItemVersioningEnabled is false.');
  });

  it('fails validation if sharingCapability has an invalid value', () => {
    const actual = commandOptionsSchema.safeParse({ id: containerTypeId, sharingCapability: 'invalid' });
    assert.strictEqual(actual.success, false);
  });

  it('fails validation if consumingTenantOverridables contains an invalid value', () => {
    const actual = commandOptionsSchema.safeParse({ id: containerTypeId, consumingTenantOverridables: 'isSearchEnabled, invalid' });
    assert.strictEqual(actual.success, false);
    assert.strictEqual(actual.error?.issues[0].message, `'isSearchEnabled, invalid' is not a valid value. Valid options are: urlTemplate, isDiscoverabilityEnabled, isSearchEnabled, isItemVersioningEnabled, itemMajorVersionLimit, maxStoragePerContainerInBytes.`);
  });

  it('fails validation if maxStoragePerContainerInBytes is specified', () => {
    const actual = commandOptionsSchema.safeParse({ id: containerTypeId, newName: 'New name', maxStoragePerContainerInBytes: 1024 });
    assert.strictEqual(actual.success, false);
    assert.strictEqual(actual.error?.issues[0].code, 'unrecognized_keys');
  });

  it('passes validation with id and a single property set to false', () => {
    const actual = commandOptionsSchema.safeParse({ id: containerTypeId, isSearchEnabled: false });
    assert.strictEqual(actual.success, true);
  });

  it('passes validation with name and all properties', () => {
    const actual = commandOptionsSchema.safeParse({ name: containerTypeName, newName: 'New name', urlTemplate, isDiscoverabilityEnabled: true, isSearchEnabled: true, isItemVersioningEnabled: true, itemMajorVersionLimit: 10, isSharingRestricted: true, sharingCapability: 'disabled', consumingTenantOverridables: 'urlTemplate,maxStoragePerContainerInBytes' });
    assert.strictEqual(actual.success, true);
  });

  it('updates only the name of a container type specified by id', async () => {
    await command.action(logger, { options: { id: containerTypeId, newName: 'Contoso CT Updated' } });

    assert.deepStrictEqual(getRequestBody(), { name: 'Contoso CT Updated', etag: 'RVRhZw==' });
    assert(loggerLogSpy.calledOnceWithExactly(updatedContainerType));
  });

  it('updates all properties of a container type specified by name', async () => {
    const getIdStub = sinon.stub(spe, 'getContainerTypeIdByName').resolves(containerTypeId);

    await command.action(logger, { options: { name: containerTypeName, newName: 'Contoso CT Updated', urlTemplate, isDiscoverabilityEnabled: false, isSearchEnabled: true, isItemVersioningEnabled: true, itemMajorVersionLimit: 10, isSharingRestricted: false, sharingCapability: 'externalUserAndGuestSharing', consumingTenantOverridables: 'isSearchEnabled, maxStoragePerContainerInBytes', verbose: true } });

    assert(getIdStub.calledOnceWithExactly(containerTypeName));
    assert.deepStrictEqual(getRequestBody(), {
      name: 'Contoso CT Updated',
      settings: {
        urlTemplate,
        isDiscoverabilityEnabled: false,
        isSearchEnabled: true,
        isItemVersioningEnabled: true,
        itemMajorVersionLimit: 10,
        isSharingRestricted: false,
        sharingCapability: 'externalUserAndGuestSharing',
        consumingTenantOverridables: 'isSearchEnabled,maxStoragePerContainerInBytes'
      },
      etag: 'RVRhZw=='
    });
    assert(loggerLogSpy.calledOnceWithExactly(updatedContainerType));
  });

  it('sends only the specified settings, including false and empty values', async () => {
    await command.action(logger, { options: { id: containerTypeId, urlTemplate: '', isSearchEnabled: false } });

    assert.deepStrictEqual(getRequestBody(), { settings: { urlTemplate: '', isSearchEnabled: false }, etag: 'RVRhZw==' });
  });

  it('does not update anything when the container type cannot be retrieved', async () => {
    getStub.restore();
    sinon.stub(request, 'get').rejects({ error: { code: 'itemNotFound', message: 'Item not found' } });

    await assert.rejects(command.action(logger, { options: { id: containerTypeId, newName: 'New name' } }),
      new CommandError('Item not found'));
    assert(patchStub.notCalled);
  });

  it('correctly handles error when the ETag no longer matches', async () => {
    patchStub.restore();
    sinon.stub(request, 'patch').rejects({ error: { code: 'invalidRequest', message: 'ETag mismatch' } });

    await assert.rejects(command.action(logger, { options: { id: containerTypeId, newName: 'New name' } }),
      new CommandError('ETag mismatch'));
  });
});
