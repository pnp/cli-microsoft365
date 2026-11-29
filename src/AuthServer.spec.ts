import assert from 'assert';
import Axios from 'axios';
import { AddressInfo } from 'net';
import sinon from 'sinon';
import { Auth } from './Auth.js';
import authServer from './AuthServer.js';
import { Logger } from './cli/Logger.js';
import { browserUtil } from './utils/browserUtil.js';

describe('AuthServer', () => {
  let log: any[];

  let callbackResolveStub: sinon.SinonStub;
  let callbackRejectStub: sinon.SinonStub;
  let openStub: sinon.SinonStub;
  let serverUrl: string = "";
  let auth: Auth;

  const logger: Logger = {
    log: async (msg: any) => log.push(msg) as any,
    logRaw: async (msg: any) => log.push(msg) as any,
    logToStderr: async (msg: any) => log.push(msg) as any
  };

  beforeEach(() => {
    log = [];
    auth = new Auth();
    auth.connection.appId = '9bc3ab49-b65d-410a-85ad-de819febfddc';
    auth.connection.tenant = '9bc3ab49-b65d-410a-85ad-de819febfddd';
    openStub = sinon.stub(browserUtil, 'open').callsFake(async () => { return; });
    callbackResolveStub = sinon.stub().callsFake(() => { });
    callbackRejectStub = sinon.stub().callsFake(() => { });
    authServer.initializeServer(auth.connection, auth.defaultResource, callbackResolveStub, callbackRejectStub, logger, true);
    const address = authServer.server.address() as AddressInfo;
    serverUrl = `http://localhost:${address?.port}`;
  });

  afterEach(() => {
    if (authServer.server.listening) {
      authServer.server.close();
    }
    openStub.restore();
  });

  it('successfully listens', (done) => {
    const server = authServer.server;

    try {
      assert(server !== undefined && server !== null);
      assert(server.listening);
      assert(serverUrl.indexOf("http://localhost:") > -1);
      done();
    }
    catch (err) {
      done(err);
    }
  });

  it('opens a v2 authorize URL with scopes instead of a v1 resource parameter', (done) => {
    setTimeout(() => {
      try {
        assert(openStub.called, 'browserUtil.open should be called');
        const url = openStub.args[0][0] as string;
        assert(url.includes('/oauth2/v2.0/authorize?'), `expected v2 authorize URL, got ${url}`);
        assert(url.includes('scope='), `expected scope parameter, got ${url}`);
        assert(url.includes(encodeURIComponent(`${auth.defaultResource}/.default`)), `expected resource/.default scope, got ${url}`);
        assert(!url.includes('&resource=') && !url.includes('?resource='), `v1 resource parameter must not be present: ${url}`);
        done();
      }
      catch (err) {
        done(err);
      }
    }, 10);
  });

  it('successfully returns an auth code', (done) => {
    const server = authServer.server;

    try {
      assert(server !== undefined && server !== null);
      assert(server.listening);
      assert(serverUrl.indexOf("http://localhost:") > -1);

      Axios.get<string>(`${serverUrl}/?code=1111`).then((response) => {
        assert(response.data.indexOf("You have logged into CLI for Microsoft 365!") > -1);
        assert(callbackResolveStub.called);
        assert(callbackResolveStub.args[0][0].code === "1111");
        assert(callbackResolveStub.args[0][0].redirectUri === serverUrl);
        assert(callbackRejectStub.notCalled);
        assert(authServer.server.listening === false, "server is closed after a successful request");
        done();
      }).catch((reason) => {
        done(reason);
      });
    }
    catch (err) {
      done(err);
    }
  });

  it('successfully returns error message only', (done) => {
    try {
      Axios.get<string>(`${serverUrl}/?error=an error has occurred`).then((response) => {
        assert(response.data.indexOf("Oops! Microsoft Entra ID replied with an error message.") > -1);
        assert(callbackResolveStub.notCalled);
        assert(callbackRejectStub.called);
        assert(callbackRejectStub.args[0][0].error === "an error has occurred");
        assert(callbackRejectStub.args[0][0].errorDescription === undefined);
        assert(authServer.server.listening === false, "server is closed after a successful request");
        done();
      }).catch((reason) => {
        done(reason);
      });
    }
    catch (err) {
      done(err);
    }
  });

  it('successfully returns error message and error description', (done) => {
    try {
      Axios.get<string>(`${serverUrl}/?error=an error has occurred&error_description=error description`).then((response) => {
        assert(response.data.indexOf("Oops! Microsoft Entra ID replied with an error message.") > -1);
        assert(callbackResolveStub.notCalled);
        assert(callbackRejectStub.called);
        assert(callbackRejectStub.args[0][0].error === "an error has occurred");
        assert(callbackRejectStub.args[0][0].errorDescription === "error description");
        assert(authServer.server.listening === false, "server is closed after a successful request");
        done();
      }).catch((reason) => {
        done(reason);
      });
    }
    catch (err) {
      done(err);
    }
  });

  it('fails if there is an invalid request', (done) => {
    try {
      Axios.get<string>(`${serverUrl}/?requestingSomthingElse=true`).then((response) => {
        assert(response.data.indexOf("Oops! This is an invalid request.") > -1);
        assert(callbackResolveStub.notCalled);
        assert(callbackRejectStub.called);
        assert(callbackRejectStub.args[0][0].error === "invalid request");
        assert(callbackRejectStub.args[0][0].errorDescription === "An invalid request has been received by the HTTP server");
        assert(authServer.server.listening === false, "server is closed after a successful request");
        done();
      }).catch((reason) => {
        done(reason);
      });
    }
    catch (err) {
      done(err);
    }
  });

  it('fails if open fails', (done) => {
    try {
      if (authServer.server.listening) {
        authServer.server.close();
      }

      openStub.restore();
      openStub = sinon.stub(browserUtil, 'open').callsFake(async () => {
        throw '';
      });
      authServer.initializeServer(auth.connection, auth.defaultResource, callbackResolveStub, callbackRejectStub, logger, true);
      setTimeout(() => {
        assert(callbackRejectStub.called);
        assert(callbackRejectStub.args[0][0].error === "Can't open the default browser");
        assert(callbackRejectStub.args[0][0].errorDescription === "Was not able to open a browser instance. Try again later or use a different authentication method.");
        assert(authServer.server.listening === false, "server is closed after a successful request");
        done();
      }, 10);
    }
    catch (err) {
      done(err);
    }
  });
});