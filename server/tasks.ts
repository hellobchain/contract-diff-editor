import { randomUUID } from 'node:crypto';
import { mkdir, readdir, readFile, rename, rm, stat, writeFile } from 'node:fs/promises';
import path from 'node:path';
import type { IgnoreRules } from '../src/diff/normalize';

export type TaskStatus = 'queued' | 'running' | 'succeeded' | 'failed';

export interface TaskState {
  taskId: string;
  status: TaskStatus;
  createdAt: string;
  startedAt?: string;
  finishedAt?: string;
  error?: string;
}

export interface TaskRequest {
  taskId: string;
  createdAt: string;
  rules: IgnoreRules;
  includeHeadersFooters: boolean;
  left: { fileName: string; bytes: number };
  right: { fileName: string; bytes: number };
}

export interface CreateTaskInput {
  leftBytes: Uint8Array;
  rightBytes: Uint8Array;
  leftFileName: string;
  rightFileName: string;
  rules: IgnoreRules;
  includeHeadersFooters: boolean;
}

export interface TaskDocuments {
  left: Buffer;
  right: Buffer;
}

export type TaskRunner = (
  taskId: string,
  request: TaskRequest,
  documents: TaskDocuments,
) => unknown;

const TASK_ID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/;

async function readJson<T>(file: string): Promise<T | null> {
  try {
    return JSON.parse(await readFile(file, 'utf8')) as T;
  } catch {
    return null;
  }
}

async function writeJson(file: string, value: unknown): Promise<void> {
  const temp = `${file}.tmp`;
  await writeFile(temp, `${JSON.stringify(value, null, 2)}\n`, 'utf8');
  await rename(temp, file);
}

/**
 * Every task owns a directory under the task root:
 * `<taskId>/{request.json,left.docx,right.docx,status.json,result.json}`.
 */
export class TaskStore {
  root: string;

  constructor(root: string) {
    this.root = root;
  }

  async init(): Promise<void> {
    await mkdir(this.root, { recursive: true });
  }

  isTaskId(taskId: string): boolean {
    return TASK_ID.test(taskId);
  }

  dirOf(taskId: string): string {
    return path.join(this.root, taskId);
  }

  async create(input: CreateTaskInput): Promise<TaskState> {
    const taskId = randomUUID();
    const createdAt = new Date().toISOString();
    const dir = this.dirOf(taskId);
    await mkdir(dir, { recursive: true });
    await Promise.all([
      writeFile(path.join(dir, 'left.docx'), input.leftBytes),
      writeFile(path.join(dir, 'right.docx'), input.rightBytes),
    ]);
    const request: TaskRequest = {
      taskId,
      createdAt,
      rules: input.rules,
      includeHeadersFooters: input.includeHeadersFooters,
      left: { fileName: input.leftFileName, bytes: input.leftBytes.byteLength },
      right: { fileName: input.rightFileName, bytes: input.rightBytes.byteLength },
    };
    const state: TaskState = { taskId, status: 'queued', createdAt };
    await writeJson(path.join(dir, 'request.json'), request);
    await writeJson(path.join(dir, 'status.json'), state);
    return state;
  }

  readState(taskId: string): Promise<TaskState | null> {
    return readJson<TaskState>(path.join(this.dirOf(taskId), 'status.json'));
  }

  readRequest(taskId: string): Promise<TaskRequest | null> {
    return readJson<TaskRequest>(path.join(this.dirOf(taskId), 'request.json'));
  }

  readResult(taskId: string): Promise<unknown | null> {
    return readJson<unknown>(path.join(this.dirOf(taskId), 'result.json'));
  }

  async readDocuments(taskId: string): Promise<TaskDocuments> {
    const dir = this.dirOf(taskId);
    const [left, right] = await Promise.all([
      readFile(path.join(dir, 'left.docx')),
      readFile(path.join(dir, 'right.docx')),
    ]);
    return { left, right };
  }

  async updateState(taskId: string, patch: Partial<TaskState>): Promise<TaskState | null> {
    const current = await this.readState(taskId);
    if (!current) return null;
    const next: TaskState = { ...current, ...patch };
    await writeJson(path.join(this.dirOf(taskId), 'status.json'), next);
    return next;
  }

  async writeResult(taskId: string, result: unknown): Promise<void> {
    await writeJson(path.join(this.dirOf(taskId), 'result.json'), result);
  }

  async remove(taskId: string): Promise<void> {
    await rm(this.dirOf(taskId), { recursive: true, force: true });
  }

  /** Tasks left mid-flight by a restart can never finish, so they are marked failed. */
  async recoverInterrupted(): Promise<number> {
    let entries: string[] = [];
    try {
      entries = await readdir(this.root);
    } catch {
      return 0;
    }
    let recovered = 0;
    for (const taskId of entries) {
      if (!this.isTaskId(taskId)) continue;
      const info = await stat(this.dirOf(taskId)).catch(() => null);
      if (!info?.isDirectory()) continue;
      const state = await this.readState(taskId);
      if (!state || (state.status !== 'queued' && state.status !== 'running')) continue;
      await this.updateState(taskId, {
        status: 'failed',
        finishedAt: new Date().toISOString(),
        error: '服务重启，任务已中断',
      });
      recovered += 1;
    }
    return recovered;
  }
}

/** Runs tasks one at a time in submission order. */
export class TaskQueue {
  store: TaskStore;
  run: TaskRunner;
  tail: Promise<void> = Promise.resolve();

  constructor(store: TaskStore, run: TaskRunner) {
    this.store = store;
    this.run = run;
  }

  enqueue(taskId: string): void {
    this.tail = this.tail.then(() => this.process(taskId)).catch(() => {});
  }

  private async process(taskId: string): Promise<void> {
    const request = await this.store.readRequest(taskId);
    if (!request) return;
    const started = await this.store.updateState(taskId, {
      status: 'running',
      startedAt: new Date().toISOString(),
    });
    if (!started) return;
    try {
      const documents = await this.store.readDocuments(taskId);
      const result = await this.run(taskId, request, documents);
      await this.store.writeResult(taskId, result);
      await this.store.updateState(taskId, {
        status: 'succeeded',
        finishedAt: new Date().toISOString(),
      });
    } catch (error) {
      await this.store.updateState(taskId, {
        status: 'failed',
        finishedAt: new Date().toISOString(),
        error: error instanceof Error ? error.message : String(error),
      });
    }
  }
}
