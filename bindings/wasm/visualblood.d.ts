export declare const STATUS: Readonly<{
  OK: 0;
  INVALID: 3;
  VBA_ERROR: 4;
  LIMIT: 5;
  UNSUPPORTED: 6;
  INTERNAL: 70;
}>;

export type StatusCode = (typeof STATUS)[keyof typeof STATUS];

export declare const STEP_NEED_HOST: 100;

export declare const TYPELIB: Readonly<{
  NONE: 0;
  WORD: 1;
  EXCEL: 2;
}>;

export declare const INVOKE_KIND: Readonly<{
  METHOD: 0;
  PROPERTY_GET: 1;
  PROPERTY_LET: 2;
  PROPERTY_SET: 3;
}>;

export type InvokeKindCode = (typeof INVOKE_KIND)[keyof typeof INVOKE_KIND];

export declare const TLV: Readonly<{
  VERSION: 1;
  MAX_DEPTH: 16;
  MAX_ARRAY_LEN: 65536;
  MAX_TOTAL_NODES: 131072;
  MAX_ARGS: 64;
  MSG_GET_ROOT: 0x01;
  MSG_INVOKE: 0x02;
  MSG_INVOKE_NAMED: 0x03;
  MSG_FILE_REQUEST: 0x04;
  MSG_EVENT_DONE: 0x05;
  MSG_FINISHED: 0x10;
  MSG_CLOSED: 0x11;
  VAL_EMPTY: 0x00;
  VAL_NULL: 0x01;
  VAL_BOOL: 0x02;
  VAL_BYTE: 0x03;
  VAL_INT: 0x04;
  VAL_LONG: 0x05;
  VAL_CURRENCY: 0x06;
  VAL_DATE: 0x07;
  VAL_DOUBLE: 0x08;
  VAL_STR: 0x09;
  VAL_OBJ: 0x0a;
  VAL_ARRAY: 0x0b;
  VAL_NOTHING: 0x0c;
  VAL_MISSING: 0x0d;
  VAL_ARRAY_2D: 0x0e;
  VAL_ERROR: 0x0f;
  VAL_SINGLE: 0x10;
  REPLY_OK: 0x00;
  REPLY_ERR: 0x01;
  REPLY_RAISE_EVENT: 0x02;
  REPLY_FILE: 0x03;
  ERR_DENIED: 0x01;
  ERR_STALE_HANDLE: 0x02;
  ERR_UNKNOWN_ROOT: 0x03;
  ERR_UNKNOWN_MEMBER: 0x04;
  ERR_INVALID_ARGS: 0x05;
  ERR_VBA: 0x06;
  FS_OPEN: 0x01;
  FS_CLOSE: 0x02;
  FS_READ_AT: 0x03;
  FS_WRITE_AT: 0x04;
  FS_SET_LENGTH: 0x05;
  FS_METADATA: 0x06;
  FS_LIST: 0x07;
  FS_CREATE_FOLDER: 0x08;
  FS_REMOVE_FOLDER: 0x09;
  FS_REMOVE_FILE: 0x0a;
  FS_RENAME: 0x0b;
  FS_SET_ATTRIBUTES: 0x0c;
  FREPLY_UNIT: 0x00;
  FREPLY_HANDLE: 0x01;
  FREPLY_BYTES: 0x02;
  FREPLY_META: 0x03;
  FREPLY_ENTRIES: 0x04;
  FREPLY_ERR: 0x05;
  FSERR_NOT_FOUND: 0x01;
  FSERR_PATH_NOT_FOUND: 0x02;
  FSERR_PERMISSION_DENIED: 0x03;
  FSERR_ALREADY_EXISTS: 0x04;
  FSERR_IS_DIRECTORY: 0x05;
  FSERR_NOT_EMPTY: 0x06;
  FSERR_INVALID_PATH: 0x07;
  FSERR_IO_ERROR: 0x08;
  FSERR_DENIED: 0x09;
}>;

export interface RunResult {
  status: StatusCode;
  output: string;
  diagnostics: string;
}

export interface RunOptions {
  maxInstructions?: number | bigint;
  entry?: string;
}

export interface SessionOptions {
  maxInstructions?: number | bigint;
}

export type ModuleKind = "standard" | "class" | "document" | "form";

export interface ModuleInput {
  name?: string;
  kind?: ModuleKind;
  source: string | Uint8Array;
}

export interface CapabilityUse {
  kind: "Clock" | "Dialogs" | "FileSystem" | "Process" | "Environment" | "Settings" | "ComActivation" | "NativeCode";
  module: string;
  line: number;
  detail: string;
}

export interface EventHandlerInfo {
  module: string;
  source: string;
  event: string;
  proc_name: string;
}

export interface MacroInfo {
  module: string;
  name: string;
  arity: number;
  is_function: boolean;
}

export interface BrokenProcedureInfo {
  module: string;
  name: string;
  code: string;
  line: number;
  message: string;
}

export interface ProgramInfo {
  capabilities: CapabilityUse[];
  handlers: EventHandlerInfo[];
  macros: MacroInfo[];
  broken_procedures?: BrokenProcedureInfo[];
}

export interface OfficeModuleInfo {
  name: string;
  kind: "standard" | "class" | "document" | "form" | "unlisted";
  host_type: string | null;
  controls: string[];
  source: string | null;
}

export interface OfficeInspection {
  schema_version: 1;
  view_locked: boolean;
  code_page: number;
  project_name: string;
  references: string[];
  modules: OfficeModuleInfo[];
  program_info: ProgramInfo | null;
  compile_diagnostics: string[];
  notes: string[];
}

export interface InspectOfficeResult {
  status: StatusCode;
  info: OfficeInspection | null;
  diagnostics: string;
}

export interface ProgramInfoResult {
  status: StatusCode;
  info: ProgramInfo | null;
  diagnostics: string;
}

export interface HostHandle {
  sessionId: bigint | number;
  objectId: number;
  generation: number;
}

export interface FsHandle {
  id: number;
  generation: number;
}

export type FsOpenMode = "read" | "write_truncate" | "write_append" | "read_write" | "read_write_create";

export type FsErrorKind =
  | "not_found"
  | "path_not_found"
  | "permission_denied"
  | "already_exists"
  | "is_directory"
  | "not_empty"
  | "invalid_path"
  | "io_error"
  | "denied";

export interface FsEntry {
  name: string;
  isDir?: boolean;
  readOnly?: boolean;
  hidden?: boolean;
  system?: boolean;
  archive?: boolean;
}

export type FileRequestMessage =
  | { kind: "file_request"; freed: HostHandle[]; fsFreed: FsHandle[]; op: "open"; path: string; mode: FsOpenMode }
  | { kind: "file_request"; freed: HostHandle[]; fsFreed: FsHandle[]; op: "close"; handle: FsHandle }
  | { kind: "file_request"; freed: HostHandle[]; fsFreed: FsHandle[]; op: "read_at"; handle: FsHandle; offset: bigint; len: bigint }
  | { kind: "file_request"; freed: HostHandle[]; fsFreed: FsHandle[]; op: "write_at"; handle: FsHandle; offset: bigint; data: Uint8Array }
  | { kind: "file_request"; freed: HostHandle[]; fsFreed: FsHandle[]; op: "set_length"; handle: FsHandle; len: bigint }
  | { kind: "file_request"; freed: HostHandle[]; fsFreed: FsHandle[]; op: "metadata"; path: string }
  | { kind: "file_request"; freed: HostHandle[]; fsFreed: FsHandle[]; op: "list"; dirPath: string }
  | { kind: "file_request"; freed: HostHandle[]; fsFreed: FsHandle[]; op: "create_folder"; path: string }
  | { kind: "file_request"; freed: HostHandle[]; fsFreed: FsHandle[]; op: "remove_folder"; path: string }
  | { kind: "file_request"; freed: HostHandle[]; fsFreed: FsHandle[]; op: "remove_file"; path: string }
  | { kind: "file_request"; freed: HostHandle[]; fsFreed: FsHandle[]; op: "rename"; oldPath: string; newPath: string }
  | { kind: "file_request"; freed: HostHandle[]; fsFreed: FsHandle[]; op: "set_attributes"; path: string; attrs: number };

export type FileReply =
  | { kind: "unit" }
  | { kind: "handle"; handle: FsHandle }
  | { kind: "bytes"; data: Uint8Array }
  | { kind: "meta"; size?: bigint | number; isDir?: boolean; readOnly?: boolean; hidden?: boolean; system?: boolean; archive?: boolean; mtimeSerial?: number }
  | { kind: "entries"; entries: FsEntry[] }
  | { kind: "err"; error: FsErrorKind; message?: string };

export interface EventDoneMessage {
  kind: "event_done";
  freed: HostHandle[];
  fsFreed: FsHandle[];
  handlersRun: number;
  args: HostValue[];
}

export interface HostCapabilities {
  filesystem?: boolean;
}

export interface SyncFileSystemHost {
  handle(msg: FileRequestMessage): FileReply;
  close?(handle: FsHandle): void;
}

export interface AsyncFileSystemHost {
  handle(msg: FileRequestMessage): FileReply | Promise<FileReply>;
  close?(handle: FsHandle): void;
}

export type HostValue =
  | { kind: "empty" }
  | { kind: "null" }
  | { kind: "bool"; value: boolean }
  | { kind: "byte"; value: number }
  | { kind: "integer"; value: number }
  | { kind: "long"; value: number }
  | { kind: "currency"; value: bigint | number }
  | { kind: "date"; value: number }
  | { kind: "single"; value: number }
  | { kind: "double"; value: number }
  | { kind: "string"; value: string }
  | { kind: "object"; handle: HostHandle }
  | { kind: "array"; items: HostValue[] }
  | { kind: "array2d"; rows: number; cols: number; lowerRow?: number; lowerCol?: number; items: HostValue[] }
  | { kind: "nothing" }
  | { kind: "missing" }
  | { kind: "error"; code: number };

export type HostError =
  | { kind: "denied"; message: string }
  | { kind: "stale_handle" }
  | { kind: "unknown_root"; name: string }
  | { kind: "unknown_member"; name: string }
  | { kind: "invalid_args"; message: string }
  | { kind: "vba"; number: number; message: string };

export interface RaiseEventPayload {
  source: HostHandle;
  eventName: string;
  args?: ReadonlyArray<HostValue>;
}

export type HostReply = { ok: HostValue } | { err: HostError };
export type HostStepReply = HostReply | { raise: RaiseEventPayload };

export interface NamedArg {
  name: string;
  value: HostValue;
}

export interface HostLimits {
  sourceBytes?: number | bigint;
  instructions?: number | bigint;
  outputBytes?: number | bigint;
  stringBytes?: number | bigint;
  callFrames?: number | bigint;
  maxHostRequests?: number | bigint;
  maxFileRequests?: number | bigint;
}

export interface HostedOptions {
  typelibs?: number;
  sessionId?: bigint | number;
  roots?: ReadonlyArray<string>;
  docHandles?: Record<string, HostHandle>;
  limits?: HostLimits;
  capabilities?: HostCapabilities;
  /**
   * When `true`, matches Microsoft Office VBE7 on-demand procedure body compilation:
   * broken dead procedures are isolated and reported in `programInfo().info.broken_procedures`
   * while healthy macros and event handlers still compile and run cleanly.
   */
  onDemandBodies?: boolean;
}

export interface SyncHost {
  sessionId?: bigint | number;
  roots?: ReadonlyArray<string>;
  getRoot(name: string): HostHandle | { err: HostError };
  invoke(receiver: HostHandle, member: string, invokeKind: InvokeKindCode, args: HostValue[]): HostValue | HostStepReply;
  invokeNamed?(
    receiver: HostHandle,
    member: string,
    invokeKind: InvokeKindCode,
    positional: HostValue[],
    named: NamedArg[]
  ): HostValue | HostStepReply;
  onEventDone?(msg: EventDoneMessage): HostValue | HostStepReply;
  releaseHandle?(handle: HostHandle): void;
  releaseFsHandle?(handle: FsHandle): void;
  filesystem?: SyncFileSystemHost;
}

export interface AsyncHost {
  sessionId?: bigint | number;
  roots?: ReadonlyArray<string>;
  getRoot(name: string): HostHandle | { err: HostError } | Promise<HostHandle | { err: HostError }>;
  invoke(
    receiver: HostHandle,
    member: string,
    invokeKind: InvokeKindCode,
    args: HostValue[]
  ): HostValue | HostStepReply | Promise<HostValue | HostStepReply>;
  invokeNamed?(
    receiver: HostHandle,
    member: string,
    invokeKind: InvokeKindCode,
    positional: HostValue[],
    named: NamedArg[]
  ): HostValue | HostStepReply | Promise<HostValue | HostStepReply>;
  onEventDone?(msg: EventDoneMessage): HostValue | HostStepReply | Promise<HostValue | HostStepReply>;
  releaseHandle?(handle: HostHandle): void;
  releaseFsHandle?(handle: FsHandle): void;
  filesystem?: AsyncFileSystemHost;
}

export interface HostedRunResult {
  status: StatusCode;
  output: string;
  diagnostics: string;
  value: { varType: number; text: string } | null;
  args: HostValue[];
  ended: boolean;
  errorCode: string | null;
  errorLine: number | null;
  vbaErrorNumber: number | null;
}

export interface OpenSessionResult extends RunResult {
  session: Session | null;
}

export interface OpenHostedSessionResult extends RunResult {
  session: HostedSession | null;
}

export declare function encodeHostReply(reply: HostReply): Uint8Array;
export declare function encodeEventArgs(args?: ReadonlyArray<HostValue>): Uint8Array;
export declare function encodeRaiseEvent(source: HostHandle, eventName: string, args?: ReadonlyArray<HostValue>): Uint8Array;
export declare function encodeFileReply(reply: FileReply): Uint8Array;
export declare function decodeStepMessage(bytes: Uint8Array): Record<string, unknown>;

export declare class Session {
  call(entry: string, ...args: Array<string | number | boolean | Uint8Array>): RunResult;
  programInfo(): ProgramInfoResult;
  close(): boolean;
}

export declare class HostedSession {
  programInfo(): ProgramInfoResult;
  attachHost(rootName: string, handle: HostHandle, owns?: boolean): RunResult;
  hasListener(source: HostHandle, eventName: string): boolean;
  call(entry: string, ...args: Array<string | number | boolean | Uint8Array>): HostedRunResult;
  callAsync(entry: string, ...args: Array<string | number | boolean | Uint8Array>): Promise<HostedRunResult>;
  raiseEvent(source: HostHandle, eventName: string, args?: ReadonlyArray<HostValue>): HostedRunResult;
  raiseEventAsync(source: HostHandle, eventName: string, args?: ReadonlyArray<HostValue>): Promise<HostedRunResult>;
  cancel(): boolean;
  close(): boolean;
}

export declare class VisualBlood {
  static create(source: BufferSource | WebAssembly.Module): Promise<VisualBlood>;
  readonly memoryBytes: number;
  readonly isDead: boolean;
  check(source: string | Uint8Array, maxInstructions?: number | bigint): RunResult;
  run(source: string | Uint8Array, options?: RunOptions | number | bigint): RunResult;
  inspectOffice(data: Uint8Array, typelibs?: number): InspectOfficeResult;
  openSession(source: string | Uint8Array, options?: SessionOptions): OpenSessionResult;
  openProject(modules: ReadonlyArray<ModuleInput>, options?: SessionOptions): OpenSessionResult;
  openOfficeHosted(data: Uint8Array, host: SyncHost | AsyncHost, options?: HostedOptions): OpenHostedSessionResult;
  openProjectHosted(modules: ReadonlyArray<ModuleInput>, host: SyncHost | AsyncHost, options?: HostedOptions): OpenHostedSessionResult;
}
