import child_process from 'child_process';
import fs from 'fs';
import os from 'os';
import path from 'path';
import { cache } from './cache.js';

function getProcessNameOnMacOs(pid: number): string | undefined {
  const res = child_process.spawnSync('ps', ['-o', 'comm=', pid.toString()], { encoding: 'utf8' });
  if (res.error || res.stderr) {
    return undefined;
  }
  else {
    return res.stdout.trim();
  }
}

function getProcessNameOnLinux(pid: number): string | undefined {
  if (!fs.existsSync(`/proc/${pid}/stat`)) {
    return undefined;
  }

  const stat: string = fs.readFileSync(`/proc/${pid}/stat`, 'utf8');
  const start: number = stat.indexOf('(');
  const end: number = stat.lastIndexOf(')');
  if (start < 0 || end <= start) {
    return undefined;
  }

  return stat.substring(start + 1, end);
}

function getProcessNameOnWindows(pid: number): string | undefined {
  const tasklist = path.join(process.env.SystemRoot || 'C:\\Windows', 'System32', 'tasklist.exe');
  const res = child_process.spawnSync(tasklist, ['/FI', `PID eq ${pid}`, '/FO', 'CSV', '/NH'], { encoding: 'utf8' });
  if (res.error || res.status !== 0) {
    return undefined;
  }

  // "pwsh.exe","12345","Console","1","98,765 K"
  const match = res.stdout.match(/^"([^"]+)","(\d+)"/m);
  return match && match[2] === pid.toString() ? match[1] : undefined;
}

export const pid = {
  getProcessName(pid: number): string | undefined {
    const cacheKey: string = `${pid.toString()}_process_name_v2`;
    let processName: string | undefined = cache.getValue(cacheKey);
    if (processName) {
      return processName;
    }

    let getPidName: ((pid: number) => string | undefined) | undefined = undefined;

    const platform: string = os.platform();
    if (platform.indexOf('win') === 0) {
      getPidName = getProcessNameOnWindows;
    }
    if (platform === 'darwin') {
      getPidName = getProcessNameOnMacOs;
    }
    if (platform === 'linux') {
      getPidName = getProcessNameOnLinux;
    }

    if (getPidName) {
      processName = getPidName(pid);
      if (processName) {
        cache.setValue(cacheKey, processName);
      }
      return processName;
    }

    return undefined;
  },
  getShellName(processName: string | undefined): string {
    if (!processName) {
      return 'unknown';
    }

    const name: string = processName
      .replace(/^.*[\\/]/, '')
      .replace(/^-/, '')
      .replace(/\.exe$/i, '')
      .toLowerCase();
    if (name === 'pwsh-preview') {
      return 'pwsh';
    }
    if (name === 'powershell_ise') {
      return 'powershell';
    }
    const shells = ['bash', 'zsh', 'fish', 'sh', 'pwsh', 'powershell', 'cmd'];

    return shells.includes(name) ? name : 'other';
  },
  isPowerShell(): boolean {
    const shellName: string = pid.getShellName(pid.getProcessName(process.ppid));
    return shellName === 'powershell' || shellName === 'pwsh';
  }
};