export declare const STATUS: Readonly<{
  OK: 0;
  INVALID: 3;
  VBA_ERROR: 4;
  LIMIT: 5;
  UNSUPPORTED: 6;
  INTERNAL: 70;
}>;

export type StatusCode = (typeof STATUS)[keyof typeof STATUS];

export interface RunResult {
  status: StatusCode;
  output: string;
  diagnostics: string;
}

export interface RunOptions {
  maxInstructions?: number;
  entry?: string;
}

export interface SessionOptions {
  maxInstructions?: number;
}

export type ModuleKind = "standard" | "class";

export interface ModuleInput {
  name?: string;
  kind?: ModuleKind;
  source: string | Uint8Array;
}

export interface OpenSessionResult extends RunResult {
  session: Session | null;
}

export declare class Session {
  call(entry: string, ...args: Array<string | number | boolean | Uint8Array>): RunResult;
  close(): boolean;
}

export declare class VisualBlood {
  static create(source: BufferSource | WebAssembly.Module): Promise<VisualBlood>;
  readonly memoryBytes: number;
  check(source: string | Uint8Array, maxInstructions?: number): RunResult;
  run(source: string | Uint8Array, options?: RunOptions | number): RunResult;
  openSession(source: string | Uint8Array, options?: SessionOptions): OpenSessionResult;
  openProject(modules: ReadonlyArray<ModuleInput>, options?: SessionOptions): OpenSessionResult;
}
