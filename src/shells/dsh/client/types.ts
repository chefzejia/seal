import type { zh } from "../client-locale.js";
import type { MandatoryKbPolicyItem, OutlineConfirmationStatus, OutlineState } from "../../../core/bid/outline.js";
import type { KbExclusionRecord } from "../../../core/bid/project.js";
import type { RequirementsState } from "../../../core/bid/requirements.js";
import type { TypographyState } from "../../../core/docx/typography.js";
import type { EditBuffer, ReviewItem } from "../../../workbench/review.js";
import type { OutlineKbRecordSummary, OutlineViewModel } from "../../../workbench/outline.js";

export type DictionaryKey = keyof typeof zh;

export interface ReactRuntime {
  createElement(type: unknown, props?: unknown, ...children: unknown[]): any;
  Fragment: unknown;
  useState<T>(
    initial: T | (() => T),
  ): [T, (value: T | ((previous: T) => T)) => void];
  useEffect(effect: () => void | (() => void), dependencies: unknown[]): void;
  useRef<T>(value: T): { current: T };
  useSyncExternalStore<T>(
    subscribe: (notify: () => void) => () => void,
    snapshot: () => T,
  ): T;
}

export type HostContext = any;

export type AsyncState<T> =
  | { kind: "loading" }
  | { kind: "error"; error: string }
  | { kind: "value"; value: T };

export type SelectedFile = {
  path: string;
  name: string;
};

export type OutlineSummaryOverview = {
  kind: "missing" | "error" | "value";
  reason?: string;
  confirmationStatus: OutlineConfirmationStatus;
  confirmedAt: string | null;
  totalNodes: number;
  includedNodes: number;
  excludedNodes: number;
  missingMaterials: number;
  needsReviewMaterials: number;
  uncoveredRequirements: number;
  c17Gaps: number;
  volumeCount: number;
  changesCount?: number;
};

export type OutlineGetResponse =
  | { kind: "not_project" }
  | {
      projectKind: "project";
      projectId: string;
      project: ReviewState["project"];
      vaultName: string | null;
      revision: string;
      projectStamp?: string;
      binding: { sessionId?: string; workspaceId?: string } | null;
      outline: OutlineState;
      view: OutlineViewModel;
      kbRecords: OutlineKbRecordSummary[];
      materials: string[];
      requirements: RequirementsState;
      mandatoryKbEntries?: MandatoryKbPolicyItem[];
      kbExclusions?: KbExclusionRecord[];
      validExcludedKbIds?: string[];
    };

export type ReviewState = {
  kind: "project" | "not_project";
  projectId: string;
  project: {
    name: string;
    vaultId: string | null;
    deadline: string;
    workflowMode?: "outline_first" | "direct";
    drafts: string[];
    tenders?: Array<{ copy: string }>;
  };
  vaultName?: string | null;
  revision: string;
  projectStamp?: string;
  ready: boolean;
  blockingCounts: Record<string, number>;
  outlineSummary?: OutlineSummaryOverview;
  typography?: TypographyState;
  limitations: string[];
  groups: Array<{
    id: string;
    count: number;
    totalCount: number;
    page: number;
    nextPage: number | null;
    items: ReviewItem[];
    sections: Array<{ key: string; label: string; count: number }>;
    activeSection: string | null;
  }>;
  exported: { files: string[]; stale: boolean } | null;
};

export interface Overview {
  projects: Array<{
    id: string;
    root: string;
    project?: ReviewState["project"];
    vaultName?: string | null;
    counts?: Record<string, number>;
    outlineSummary?: OutlineSummaryOverview;
    binding?: { sessionId?: string; workspaceId?: string };
    error?: string;
  }>;
  vaults: Array<{
    vaultId: string;
    name?: string;
    creditCode?: string;
    recordCount?: number;
    evidenceCount?: number;
    materialCount?: number;
    expiring?: number;
    unknown?: number;
    unverified?: number;
    pendingCandidateCount?: number;
    subjectName?: string;
    subjectVerified?: boolean;
    error?: string;
  }>;
  environment?: {
    platform: string;
    pdfEngine: "builtin-pdfium" | "poppler";
    libreOffice: { available: boolean; binaryPath: string | null };
  };
}

export interface ActionController {
  busy: boolean;
  error: string;
  notice: string;
  run: (operation: () => Promise<unknown>, success?: string) => Promise<void>;
}

export interface ResourceController<T> {
  state: AsyncState<T>;
  reload: () => void;
}

export interface InlineDeleteController {
  targetKey: string | null;
  busy: boolean;
  error: string;
  open: (key: string) => void;
  close: () => void;
  reset: () => void;
  confirm: (key: string, operation: () => Promise<void>) => Promise<boolean>;
}

export interface ClientRuntime {
  React: ReactRuntime;
  h: ReactRuntime["createElement"];
  ctx: HostContext;
  panelId: string;
  t: (key: DictionaryKey) => string;
  hasStoredEdits: (prefix?: string) => boolean;
  navigate: (operation: () => void) => void;
  openGlobalOutlineEditor: (projectId: string, focusNodeId?: string) => void;
  outlineStatusMeta: (summary?: OutlineSummaryOverview) => {
    label: string;
    className: string;
  };
  api: <T = any>(
    operation: string,
    values?: Record<string, unknown>,
    signal?: AbortSignal,
  ) => Promise<T>;
  useResource: <T>(
    load: (signal: AbortSignal) => Promise<T>,
    dependencies: unknown[],
  ) => ResourceController<T>;
  useProjectAutoRefresh: (options: {
    enabled: boolean;
    projectId?: string;
    cwd?: string;
    initialStamp?: string;
    sessionSignal?: string;
    sessionBusy?: boolean;
    onChange(): void;
  }) => void;
  useAction: () => ActionController;
  actionStatus: (action: ActionController) => any;
  resourceStatus: <T>(resource: ResourceController<T>) => any;
  useInlineDelete: () => InlineDeleteController;
  renderDeleteConfirm: (props: {
    active: boolean;
    prompt: string;
    busy: boolean;
    error: string;
    onConfirm(): void;
    onCancel(): void;
  }) => any;
  useBuffers: (storageKey: string) => {
    buffers: Record<string, EditBuffer>;
    setBuffers: (
      value:
        | Record<string, EditBuffer>
        | ((previous: Record<string, EditBuffer>) => Record<string, EditBuffer>),
    ) => void;
    dirty: boolean;
  };
  chooseFiles: (
    files: FileList | File[],
    allowAny?: boolean,
  ) => SelectedFile[];
  FilePicker: (props: {
    label: string;
    accept?: string;
    allowAny?: boolean;
    onFiles(files: SelectedFile[]): void;
  }) => any;
  SelectedFileChips: (props: {
    files: readonly SelectedFile[];
    onRemove: (index: number) => void;
  }) => any;
  InlineAiAskForm: (props: {
    value: string;
    onChange: (next: string) => void;
    busy: boolean;
    onSubmit: () => void;
  }) => any;
  OutlineConfirmMissingBanner: (props: {
    missingCount: number;
    busy: boolean;
    onConfirmAnyway: () => void;
    onCancel: () => void;
    extraAction?: { label: string; onClick: () => void };
    cancelClassName?: string;
  }) => any;
  send: (sessionId: string, text: string, signal?: AbortSignal) => Promise<void>;
  openReview: (sessionId: string) => void;
  NavigationCommit: () => any;
  renameWorkspaceDisplay: (
    workspace: { workspaceId: string; title?: string },
    desiredTitle: string | null | undefined,
    fallbackId?: string,
  ) => Promise<void>;
  associate: (
    project: {
      id: string;
      root: string;
      vaultName?: string | null;
      project?: {
        name: string;
        deadline: string;
        vaultId: string | null;
        tenders?: Array<{ copy: string }>;
      };
    },
    prompt: boolean,
  ) => Promise<void>;
  Icon: () => any;
}
