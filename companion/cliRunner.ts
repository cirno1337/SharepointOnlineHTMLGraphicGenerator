import { spawn as nodeSpawn, type ChildProcess, type SpawnOptions } from 'node:child_process';
import { SHELL_SAFE_ARG, buildCliArgs, type CliOperation, type CliOperationRunner, type CliRawResult, type CliRunOptions } from '../src/core/connectors/cli/operations';

type SpawnFn = (command: string, args: readonly string[], options: SpawnOptions) => ChildProcess;

export interface NodeRunnerOptions {
  /** Executable name; "m365" by default. Never taken from user input. */
  executable?: string;
  platform?: NodeJS.Platform;
  spawnImpl?: SpawnFn;
}

/**
 * Runs allow-listed CLI operations with a direct process spawn: argument arrays, no shell where avoidable,
 * timeout, output cap, cancellation. It never reads the CLI's token cache or connection files and never signs in.
 * On Windows the `m365` shim is a .cmd file that Node can only start through a shell, so every argument must then
 * match a strict metacharacter-free pattern first (otherwise the operation is refused).
 */
export class NodeCliRunner implements CliOperationRunner {
  private readonly executable: string;
  private readonly platform: NodeJS.Platform;
  private readonly spawnFn: SpawnFn;

  constructor(options: NodeRunnerOptions = {}) {
    this.executable = options.executable ?? 'm365';
    this.platform = options.platform ?? process.platform;
    this.spawnFn = options.spawnImpl ?? (nodeSpawn as SpawnFn);
  }

  execute(op: CliOperation, options: CliRunOptions): Promise<CliRawResult> {
    const args = buildCliArgs(op); // validates and builds; throws for anything outside the allow-list
    const windows = this.platform === 'win32';
    if (windows && !args.every((a) => SHELL_SAFE_ARG.test(a))) {
      return Promise.resolve({ exitCode: 2, stdout: '', stderr: 'unsupported characters in an argument on Windows' });
    }
    return new Promise<CliRawResult>((resolve) => {
      let child: ChildProcess;
      try {
        child = this.spawnFn(windows ? `${this.executable}.cmd` : this.executable, args, { shell: windows, windowsHide: true, stdio: ['ignore', 'pipe', 'pipe'] });
      } catch {
        resolve({ exitCode: null, stdout: '', stderr: '', notInstalled: true });
        return;
      }
      let stdout = '';
      let stderr = '';
      let bytes = 0;
      let done = false;
      let timedOut = false;
      let cancelled = false;
      let truncated = false;
      const finish = (r: Partial<CliRawResult>) => {
        if (done) return;
        done = true;
        clearTimeout(timer);
        options.signal?.removeEventListener('abort', onAbort);
        resolve({ exitCode: null, stdout, stderr, ...(timedOut ? { timedOut } : {}), ...(cancelled ? { cancelled } : {}), ...(truncated ? { outputTruncated: truncated } : {}), ...r });
      };
      const kill = () => {
        try {
          child.kill();
        } catch {
          /* already gone */
        }
      };
      const timer = setTimeout(() => {
        timedOut = true;
        kill();
      }, options.timeoutMs);
      const onAbort = () => {
        cancelled = true;
        kill();
      };
      if (options.signal?.aborted) onAbort();
      else options.signal?.addEventListener('abort', onAbort, { once: true });
      child.stdout?.on('data', (d: Buffer) => {
        bytes += d.length;
        if (bytes > options.maxOutputBytes) {
          if (!truncated) {
            truncated = true;
            kill();
          }
          return;
        }
        stdout += d.toString('utf8');
      });
      child.stderr?.on('data', (d: Buffer) => {
        if (stderr.length < 4000) stderr += d.toString('utf8');
      });
      child.on('error', (e: NodeJS.ErrnoException) => finish(e.code === 'ENOENT' ? { notInstalled: true } : { exitCode: 1, stderr: 'process error' }));
      child.on('close', (code) => {
        // On Windows a missing command inside the command interpreter exits 1 with "not recognized"
        const missing = windows && /is not recognized|not found/i.test(stderr) && stdout === '';
        finish(missing ? { exitCode: code, notInstalled: true } : { exitCode: code });
      });
    });
  }
}
