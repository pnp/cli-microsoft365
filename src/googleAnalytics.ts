import Axios from 'axios';
import Configstore from 'configstore';
import crypto from 'crypto';
import fs from 'fs';
import os from 'os';
import path from 'path';
import url from 'url';
import config from './config.js';
import { app } from './utils/app.js';

const measurementId = 'G-4BNT8MQCYT';
const apiSecret = 'mm_3WD_TRuO-9MKsuZnhDQ';
const endpoint = 'https://www.google-analytics.com/mp/collect';
const clientIdSetting = 'telemetryClientId';
const requestTimeout = 3000;
const __dirname = url.fileURLToPath(new URL('.', import.meta.url));

export interface TelemetryContext {
  sessionId: string;
  shell: string;
  host: string;
}

interface GoogleAnalyticsEvent {
  name: string;
  params: Record<string, string | number>;
}

const commonProperties: Record<string, string> = {
  version: `${app.packageJson().version}${fs.existsSync(path.join(__dirname, `..${path.sep}src`)) ? '-dev' : ''}`,
  node: process.version,
  os: os.platform(),
  env: process.env.CLIMICROSOFT365_ENV ?? '',
  ci: Boolean(process.env.CI).toString()
};

function getClientId(): string {
  const store = new Configstore(config.configstoreName);
  let clientId = store.get(clientIdSetting) as string | undefined;

  if (!clientId) {
    clientId = crypto.randomUUID();
    store.set(clientIdSetting, clientId);
  }

  return clientId;
}

function getSessionId(sessionId: string): number {
  return parseInt(crypto.createHash('sha256').update(sessionId).digest('hex').substring(0, 12), 16);
}

function toEventValue(value: unknown): string | number {
  if (typeof value === 'number') {
    return value;
  }

  return String(value);
}

function getEvents(commandName: string, properties: Record<string, unknown>, context: TelemetryContext): GoogleAnalyticsEvent[] {
  const sessionId = getSessionId(context.sessionId);
  const params: Record<string, string | number> = {
    ['command_name']: commandName,
    ...commonProperties,
    shell: context.shell,
    host: context.host,
    ['session_id']: sessionId,
    ['engagement_time_msec']: 1
  };

  for (const [name, value] of Object.entries(properties)) {
    if (typeof value !== 'undefined' && (Object.prototype.hasOwnProperty.call(params, name) || Object.keys(params).length < 25)) {
      params[name] = toEventValue(value);
    }
  }

  params.shell = context.shell;
  params.host = context.host;
  params['session_id'] = sessionId;
  params['engagement_time_msec'] = 1;

  return [{
    name: 'command_used',
    params
  }];
}

async function sendEvents(events: GoogleAnalyticsEvent[]): Promise<void> {
  const clientId = getClientId();
  const response = await Axios.post(`${endpoint}?measurement_id=${measurementId}&api_secret=${apiSecret}`, {
    ['client_id']: clientId,
    events
  }, {
    headers: {
      'Content-Type': 'application/json'
    },
    timeout: requestTimeout,
    validateStatus: () => true
  });

  if (response.status < 200 || response.status >= 300) {
    throw new Error(`Google Analytics returned ${response.status}`);
  }
}

export const googleAnalytics = {
  commonProperties,
  trackEvent: async (commandName: string, properties: Record<string, unknown>, context: TelemetryContext): Promise<void> => {
    await sendEvents(getEvents(commandName, properties, context));
  },
  trackException: async (exception: unknown, context: TelemetryContext): Promise<void> => {
    const description = exception instanceof Error ? exception.message : String(exception);
    await sendEvents([{
      name: 'exception',
      params: {
        description: description.substring(0, 100),
        ...commonProperties,
        shell: context.shell,
        host: context.host,
        ['session_id']: getSessionId(context.sessionId),
        ['engagement_time_msec']: 1
      }
    }]);
  }
};