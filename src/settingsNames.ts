const settingsNames = {
  authType: 'authType',
  autoOpenLinksInBrowser: 'autoOpenLinksInBrowser',
  clientId: 'clientId',
  clientSecret: 'clientSecret',
  clientCertificateFile: 'clientCertificateFile',
  clientCertificateBase64Encoded: 'clientCertificateBase64Encoded',
  clientCertificatePassword: 'clientCertificatePassword',
  copyDeviceCodeToClipboard: 'copyDeviceCodeToClipboard',
  csvEscape: 'csvEscape',
  csvHeader: 'csvHeader',
  csvQuote: 'csvQuote',
  csvQuoted: 'csvQuoted',
  csvQuotedEmpty: 'csvQuotedEmpty',
  disableTelemetry: 'disableTelemetry',
  errorOutput: 'errorOutput',
  helpMode: 'helpMode',
  helpTarget: 'helpTarget',
  output: 'output',
  printErrorsAsPlainText: 'printErrorsAsPlainText',
  prompt: 'prompt',
  promptListPageSize: 'promptListPageSize',
  showHelpOnFailure: 'showHelpOnFailure',
  tenantId: 'tenantId'
};

type SettingName = keyof typeof settingsNames;
type SettingDefaultValue = boolean | number | string | undefined;
type SettingDefaultValueResolver = () => SettingDefaultValue;

const settingsDefaultValues: Record<SettingName, SettingDefaultValue | SettingDefaultValueResolver> = {
  authType: 'deviceCode',
  autoOpenLinksInBrowser: false,
  clientId: () => process.env.CLIMICROSOFT365_ENTRAAPPID,
  clientSecret: undefined,
  clientCertificateFile: undefined,
  clientCertificateBase64Encoded: undefined,
  clientCertificatePassword: undefined,
  copyDeviceCodeToClipboard: false,
  csvEscape: '"',
  csvHeader: true,
  csvQuote: '"',
  csvQuoted: false,
  csvQuotedEmpty: false,
  disableTelemetry: false,
  errorOutput: 'stderr',
  helpMode: 'options',
  helpTarget: 'console',
  output: 'json',
  printErrorsAsPlainText: true,
  prompt: true,
  promptListPageSize: 7,
  showHelpOnFailure: true,
  tenantId: () => process.env.CLIMICROSOFT365_TENANT || 'common'
};

function getDefaultSettingValue<TValue>(settingName: string): TValue {
  const defaultValue = settingsDefaultValues[settingName as SettingName];

  return (typeof defaultValue === 'function' ? defaultValue() : defaultValue) as TValue;
}

export { getDefaultSettingValue, settingsNames };
