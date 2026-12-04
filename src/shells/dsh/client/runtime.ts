import { ReviewNavigation } from "../../../workbench/navigation.js";
import { createInlineDeleteController } from "../../../workbench/knowledge.js";
import { buildBidStartupPrompt } from "../../../workbench/requirements.js";
import { dirtyBuffers, type EditBuffer } from "../../../workbench/review.js";
import type {
  AsyncState,
  ClientRuntime,
  DictionaryKey,
  HostContext,
  OutlineSummaryOverview,
  ReactRuntime,
  SelectedFile,
} from "./types.js";

const hostBridgeWindow = () =>
  window as unknown as {
    __DSH_HOST_PATHS__?: { pathFor(file: File): string };
  };

/** Create shared host bindings, hooks, API transport, and small UI primitives for all DSH views. */
export function createClientRuntime(
  React: ReactRuntime,
  ctx: HostContext,
  config: { ns: string; panelId: string },
): ClientRuntime {
  const h = React.createElement;
  const t = ctx.locale.bind(config.ns) as (key: DictionaryKey) => string;

  const hasStoredEdits = (prefix = "seal:buffers:") =>
    (prefix === "seal:buffers:" &&
      sessionStorage.getItem("seal:outline-dirty") === "1") ||
    Object.keys(sessionStorage)
      .filter((key) => key.startsWith(prefix))
      .some((key) => {
        try {
          return dirtyBuffers(JSON.parse(sessionStorage.getItem(key)!));
        } catch {
          return false;
        }
      });

  const navigate = (operation: () => void) => {
    if (!hasStoredEdits() || window.confirm(t("leave"))) operation();
  };

  const openGlobalOutlineEditor = (
    projectId: string,
    focusNodeId?: string,
  ) => {
    try {
      sessionStorage.setItem("seal:outline-project-id", projectId);
      sessionStorage.setItem("seal:global-tab", "outline");
      if (focusNodeId) {
        sessionStorage.setItem("seal:outline-focus-node", focusNodeId);
      } else {
        sessionStorage.removeItem("seal:outline-focus-node");
      }
    } catch {
      /* Ignore storage errors. */
    }
    window.dispatchEvent(
      new CustomEvent("seal:open-outline", {
        detail: { projectId, focusNodeId },
      }),
    );
    ctx.layout.selectPanel(config.panelId);
  };

  function outlineStatusMeta(summary?: OutlineSummaryOverview) {
    if (!summary || summary.kind === "missing") {
      return {
        label: t("outlineStatusMissing"),
        className: "seal-badge",
      };
    }
    if (summary.kind === "error") {
      return {
        label: t("outlineStatusError"),
        className: "seal-badge seal-badge-error",
      };
    }
    if (summary.confirmationStatus === "invalid_signature") {
      return {
        label: t("outlineStatusInvalidSig"),
        className: "seal-badge seal-badge-error",
      };
    }
    if (summary.confirmationStatus === "confirmed") {
      return {
        label: t("outlineStatusConfirmed"),
        className: "seal-badge seal-badge-ok",
      };
    }
    if (summary.confirmationStatus === "stale") {
      return {
        label: t("outlineStatusStale"),
        className: "seal-badge seal-badge-warn",
      };
    }
    const parts = [
      t("outlineStatusUnconfirmed"),
      `${summary.includedNodes} ${t("outlineStatsNodes")}`,
    ];
    if (summary.missingMaterials > 0) {
      parts.push(`${summary.missingMaterials} ${t("outlineMissingMatShort")}`);
    }
    return {
      label: parts.join(" · "),
      className: "seal-badge seal-badge-info",
    };
  }

  async function api<T = any>(
    operation: string,
    values: Record<string, unknown> = {},
    signal?: AbortSignal,
  ): Promise<T> {
    const response = await fetch("/api/seal/action", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ ...values, operation }),
      signal,
    });
    const result = await response.json();
    if (!response.ok) throw new Error(result.error ?? `${response.status}`);
    return result as T;
  }

  function useResource<T>(
    load: (signal: AbortSignal) => Promise<T>,
    dependencies: unknown[],
  ) {
    const [state, setState] = React.useState<AsyncState<T>>({
      kind: "loading",
    });
    const [revision, setRevision] = React.useState(0);
    const dependencyKey = JSON.stringify(dependencies);
    const previousDependencies = React.useRef(dependencyKey);
    React.useEffect(() => {
      const controller = new AbortController();
      if (previousDependencies.current !== dependencyKey) {
        previousDependencies.current = dependencyKey;
        setState({ kind: "loading" });
      }
      load(controller.signal).then(
        (value) => {
          if (!controller.signal.aborted) setState({ kind: "value", value });
        },
        (error) => {
          if (!controller.signal.aborted) {
            setState({
              kind: "error",
              error: String(error.message ?? error),
            });
          }
        },
      );
      return () => controller.abort();
    }, [...dependencies, revision]);
    return { state, reload: () => setRevision((value) => value + 1) };
  }

  function useProjectAutoRefresh(options: {
    enabled: boolean;
    projectId?: string;
    cwd?: string;
    initialStamp?: string;
    sessionSignal?: string;
    sessionBusy?: boolean;
    onChange(): void;
  }) {
    const onChangeRef = React.useRef(options.onChange);
    onChangeRef.current = options.onChange;
    const lastStampRef = React.useRef<string | null>(
      options.initialStamp ?? null,
    );
    const prevInitialStampRef = React.useRef<string | undefined>(
      options.initialStamp,
    );
    const prevBusyRef = React.useRef<boolean>(options.sessionBusy === true);
    const targetKey = `${options.projectId ?? ""}|${options.cwd ?? ""}`;
    const prevTargetRef = React.useRef(targetKey);
    if (prevTargetRef.current !== targetKey) {
      prevTargetRef.current = targetKey;
      prevInitialStampRef.current = options.initialStamp;
      lastStampRef.current = options.initialStamp ?? null;
      prevBusyRef.current = options.sessionBusy === true;
    } else if (
      options.initialStamp &&
      options.initialStamp !== prevInitialStampRef.current
    ) {
      prevInitialStampRef.current = options.initialStamp;
      lastStampRef.current = options.initialStamp;
    }
    React.useEffect(() => {
      if (!options.enabled || (!options.projectId && !options.cwd)) return;
      let disposed = false;
      let inFlight = false;
      let controller: AbortController | null = null;
      const check = () => {
        if (
          disposed ||
          inFlight ||
          (typeof document !== "undefined" &&
            document.visibilityState === "hidden")
        ) {
          return;
        }
        inFlight = true;
        controller = new AbortController();
        const payload = options.projectId
          ? { projectId: options.projectId }
          : { cwd: options.cwd };
        api<{ kind: string; stamp?: string }>(
          "project_stamp",
          payload,
          controller.signal,
        )
          .then((res) => {
            if (disposed || res.kind !== "project" || !res.stamp) return;
            if (lastStampRef.current === null) {
              lastStampRef.current = res.stamp;
            } else if (lastStampRef.current !== res.stamp) {
              lastStampRef.current = res.stamp;
              onChangeRef.current();
            }
          })
          .catch(() => {
            /* Ignore transient background poll errors. */
          })
          .finally(() => {
            inFlight = false;
          });
      };
      const pollIntervalMs = options.sessionBusy ? 12000 : 3000;
      const timer = window.setInterval(check, pollIntervalMs);
      const onFocus = () => check();
      const onVisibility = () => {
        if (document.visibilityState !== "hidden") check();
      };
      window.addEventListener("focus", onFocus);
      document.addEventListener("visibilitychange", onVisibility);
      const becameIdle = prevBusyRef.current && options.sessionBusy === false;
      prevBusyRef.current = options.sessionBusy === true;
      if (becameIdle || (!options.sessionBusy && options.sessionSignal !== undefined)) {
        check();
      }
      return () => {
        disposed = true;
        window.clearInterval(timer);
        window.removeEventListener("focus", onFocus);
        document.removeEventListener("visibilitychange", onVisibility);
        controller?.abort();
      };
    }, [
      options.enabled,
      options.projectId,
      options.cwd,
      options.sessionSignal,
      options.sessionBusy,
    ]);
  }

  function useAction() {
    const [busy, setBusy] = React.useState(false),
      [error, setError] = React.useState(""),
      [notice, setNotice] = React.useState("");
    return {
      busy,
      error,
      notice,
      run: async (operation: () => Promise<unknown>, success?: string) => {
        if (busy) return;
        setBusy(true);
        setError("");
        setNotice("");
        try {
          await operation();
          if (success) setNotice(success);
        } catch (err) {
          setError(err instanceof Error ? err.message : String(err));
        } finally {
          setBusy(false);
        }
      },
    };
  }

  function actionStatus(action: ReturnType<typeof useAction>) {
    return h(
      React.Fragment,
      null,
      action.busy &&
        h("p", { role: "status", className: "seal-muted" }, t("loading")),
      action.error &&
        h("p", { role: "alert", className: "seal-error" }, action.error),
      action.notice &&
        h("p", { role: "status", className: "seal-notice" }, action.notice),
    );
  }

  function resourceStatus<T>(resource: {
    state: AsyncState<T>;
    reload(): void;
  }) {
    if (resource.state.kind === "loading") {
      return h("p", { role: "status", className: "seal-muted" }, t("loading"));
    }
    if (resource.state.kind === "error") {
      return h(
        "div",
        { role: "alert", className: "seal-error" },
        h("p", null, resource.state.error),
        h("button", { onClick: resource.reload }, t("retry")),
      );
    }
    return null;
  }

  function useInlineDelete() {
    const [state, setState] = React.useState(() => ({
      armedKey: null as string | null,
      busy: false,
      error: "",
    }));
    const controllerRef = React.useRef<ReturnType<
      typeof createInlineDeleteController
    > | null>(null);
    if (!controllerRef.current) {
      controllerRef.current = createInlineDeleteController(setState);
    }
    const controller = controllerRef.current;
    return {
      targetKey: state.armedKey,
      busy: state.busy,
      error: state.error,
      open: (key: string) => controller.arm(key),
      close: () => controller.cancel(),
      reset: () => controller.reset(),
      confirm: (key: string, operation: () => Promise<void>) =>
        controller.confirm(key, operation),
    };
  }

  function renderDeleteConfirm(props: {
    active: boolean;
    prompt: string;
    busy: boolean;
    error: string;
    onConfirm(): void;
    onCancel(): void;
  }) {
    if (!props.active) return null;
    return h(
      "div",
      {
        className: "seal-confirm-inline",
        role: "region",
        "aria-label": t("confirmDelete"),
      },
      h("span", { className: "seal-confirm-inline-text" }, props.prompt),
      h(
        "span",
        { className: "seal-confirm-inline-note" },
        t("deleteWarningCopyOnly"),
      ),
      h(
        "div",
        { className: "seal-row" },
        h(
          "button",
          {
            type: "button",
            className: "seal-btn-danger-solid seal-btn-sm",
            disabled: props.busy,
            onClick: props.onConfirm,
          },
          props.busy ? t("deleting") : t("confirmDelete"),
        ),
        h(
          "button",
          {
            type: "button",
            className: "seal-btn-sm",
            disabled: props.busy,
            onClick: props.onCancel,
          },
          t("cancelDelete"),
        ),
      ),
      props.error &&
        h(
          "p",
          {
            className: "seal-error",
            role: "alert",
            style: { margin: 0 },
          },
          props.error,
        ),
    );
  }

  function useBuffers(storageKey: string) {
    const read = (): Record<string, EditBuffer> => {
      try {
        return JSON.parse(sessionStorage.getItem(storageKey) ?? "{}");
      } catch {
        return {};
      }
    };
    const [state, setState] = React.useState(() => ({
      key: storageKey,
      buffers: read(),
    }));
    const buffers = state.key === storageKey ? state.buffers : read();
    if (state.key !== storageKey) setState({ key: storageKey, buffers });
    const setBuffers = (
      value:
        | Record<string, EditBuffer>
        | ((
            previous: Record<string, EditBuffer>,
          ) => Record<string, EditBuffer>),
    ) => {
      const next = typeof value === "function" ? value(buffers) : value;
      // Synchronous persistence also covers a host navigation in this event turn.
      sessionStorage.setItem(storageKey, JSON.stringify(next));
      setState({ key: storageKey, buffers: next });
    };
    React.useEffect(() => {
      sessionStorage.setItem(storageKey, JSON.stringify(buffers));
      const warn = (event: BeforeUnloadEvent) => {
        if (dirtyBuffers(buffers)) {
          event.preventDefault();
          event.returnValue = "";
        }
      };
      window.addEventListener("beforeunload", warn);
      return () => window.removeEventListener("beforeunload", warn);
    }, [buffers, storageKey]);
    return { buffers, setBuffers, dirty: dirtyBuffers(buffers) };
  }

  function chooseFiles(
    files: FileList | File[],
    allowAny = false,
  ): SelectedFile[] {
    const bridge = hostBridgeWindow().__DSH_HOST_PATHS__;
    if (!bridge) throw new Error(t("bridgeUnavailable"));
    return Array.from(files).map((file) => {
      if (!allowAny && !/\.docx?$/i.test(file.name)) {
        throw new Error(t("invalidFiles"));
      }
      const path = bridge.pathFor(file);
      if (!path) throw new Error(t("bridgeUnavailable"));
      return { path, name: file.name };
    });
  }

  function FilePicker(props: {
    label: string;
    accept?: string;
    allowAny?: boolean;
    onFiles(files: SelectedFile[]): void;
  }) {
    const [error, setError] = React.useState("");
    const [dragActive, setDragActive] = React.useState(false);
    const inputRef = React.useRef<HTMLInputElement | null>(null);
    const read = (files: FileList | File[]) => {
      try {
        props.onFiles(chooseFiles(files, Boolean(props.allowAny)));
        setError("");
      } catch (err) {
        setError(err instanceof Error ? err.message : String(err));
      }
    };
    const openPicker = () => inputRef.current?.click();
    return h(
      "div",
      {
        className: `seal-drop${dragActive ? " seal-drop-active" : ""}`,
        onClick: openPicker,
        onDragOver: (event: DragEvent) => {
          event.preventDefault();
          if (!dragActive) setDragActive(true);
        },
        onDragLeave: () => setDragActive(false),
        onDrop: (event: DragEvent) => {
          event.preventDefault();
          setDragActive(false);
          if (event.dataTransfer) read(event.dataTransfer.files);
        },
      },
      h("input", {
        ref: inputRef,
        type: "file",
        className: "seal-sr-only",
        "aria-label": props.label,
        ...(props.accept ? { accept: props.accept } : {}),
        multiple: true,
        onClick: (event: MouseEvent) => event.stopPropagation(),
        onChange: (event: any) => read(event.target.files),
      }),
      h(
        "div",
        { className: "seal-drop-body" },
        h(
          "div",
          { className: "seal-drop-lead" },
          h(
            "svg",
            {
              className: "seal-drop-icon",
              viewBox: "0 0 24 24",
              width: 20,
              height: 20,
              fill: "none",
              stroke: "currentColor",
              strokeWidth: 1.6,
              "aria-hidden": true,
            },
            h("path", {
              d: "M12 16V4m0 0-4 4m4-4 4 4M4 16v3a1 1 0 0 0 1 1h14a1 1 0 0 0 1-1v-3",
            }),
          ),
          h("span", null, props.label),
        ),
        h(
          "button",
          {
            type: "button",
            className: "seal-btn-sm",
            onClick: (event: MouseEvent) => {
              event.stopPropagation();
              openPicker();
            },
          },
          t("chooseFiles"),
        ),
      ),
      error && h("p", { className: "seal-error", role: "alert" }, error),
    );
  }

  function SelectedFileChips(props: {
    files: readonly SelectedFile[];
    onRemove: (index: number) => void;
  }) {
    if (props.files.length === 0) return null;
    return h(
      "div",
      { className: "seal-chips" },
      ...props.files.map((file, index) =>
        h(
          "span",
          { key: `${file.path}:${index}`, className: "seal-chip" },
          h("span", { className: "seal-chip-text", title: file.name }, file.name),
          h(
            "button",
            {
              type: "button",
              className: "seal-chip-remove",
              "aria-label": file.name,
              onClick: () => props.onRemove(index),
            },
            "×",
          ),
        ),
      ),
    );
  }

  function InlineAiAskForm(props: {
    value: string;
    onChange: (next: string) => void;
    busy: boolean;
    onSubmit: () => void;
  }) {
    return h(
      "div",
      { className: "seal-stack seal-divider" },
      h(
        "label",
        null,
        t("aiRequest"),
        h("textarea", {
          value: props.value,
          onChange: (event: any) => props.onChange(event.target.value),
        }),
      ),
      h(
        "button",
        {
          disabled: props.busy || !props.value.trim(),
          onClick: props.onSubmit,
        },
        t("send"),
      ),
    );
  }

  function OutlineConfirmMissingBanner(props: {
    missingCount: number;
    busy: boolean;
    onConfirmAnyway: () => void;
    onCancel: () => void;
    extraAction?: { label: string; onClick: () => void };
    cancelClassName?: string;
  }) {
    return h(
      "div",
      { className: "seal-confirm-inline", role: "region" },
      h(
        "span",
        { className: "seal-confirm-inline-text" },
        `${t("outlineConfirmMissingWarn")}（${props.missingCount} ${t("count")}）`,
      ),
      h(
        "div",
        { className: "seal-row" },
        h(
          "button",
          {
            type: "button",
            className: "seal-btn-primary seal-btn-sm",
            disabled: props.busy,
            onClick: props.onConfirmAnyway,
          },
          t("outlineConfirmAnyway"),
        ),
        props.extraAction &&
          h(
            "button",
            {
              type: "button",
              className: "seal-btn-sm",
              disabled: props.busy,
              onClick: props.extraAction.onClick,
            },
            props.extraAction.label,
          ),
        h(
          "button",
          {
            type: "button",
            className:
              props.cancelClassName ??
              (props.extraAction ? "seal-btn-ghost seal-btn-sm" : "seal-btn-sm"),
            disabled: props.busy,
            onClick: props.onCancel,
          },
          t("cancelDelete"),
        ),
      ),
    );
  }

  async function send(sessionId: string, text: string, signal?: AbortSignal) {
    const result = await ctx.sessions.using(
      sessionId,
      { source: "controllerOperation", signal },
      async (reference: any) => {
        const binding = await reference.ready;
        return binding.session.prompt([{ type: "text", text }], "queue", signal);
      },
    );
    if (!result.ok) throw new Error(result.error?.message ?? t("unavailable"));
  }

  const reviewNavigation = new ReviewNavigation({
    selectSession: (id) => ctx.uiWorkspace.openSession(id),
    beginNavigation: () => ctx.layout.beginNavigation(),
    openReview: () => ctx.sidebarRight.openTab("seal"),
  });
  const openReview = (sessionId: string) => reviewNavigation.open(sessionId);

  function NavigationCommit() {
    const navigation = React.useSyncExternalStore(
      reviewNavigation.subscribe,
      reviewNavigation.snapshot,
    );
    const sessionId = React.useSyncExternalStore<string | undefined>(
      (listener) => ctx.sidebarRight.mounted.subscribe(listener),
      () => ctx.sidebarRight.mounted.getSnapshot(),
    );
    React.useEffect(() => {
      reviewNavigation.commit(sessionId);
    }, [navigation.request, sessionId]);
    return navigation.error
      ? h(
          "p",
          {
            role: "alert",
            className: "seal-ui seal-error",
            style: { pointerEvents: "auto", padding: 12 },
          },
          navigation.error,
        )
      : null;
  }

  async function renameWorkspaceDisplay(
    workspace: { workspaceId: string; title?: string },
    desiredTitle: string | null | undefined,
    fallbackId?: string,
  ) {
    const title = desiredTitle?.trim();
    if (!title || typeof ctx.workspaces.rename !== "function") return;
    if (workspace.title === title) return;
    try {
      await ctx.workspaces.rename(workspace.workspaceId, title);
    } catch {
      if (!fallbackId) return;
      try {
        await ctx.workspaces.rename(
          workspace.workspaceId,
          `${title} · ${fallbackId.slice(-6)}`,
        );
      } catch {
        /* Ignore display-title conflicts so session launch never fails. */
      }
    }
  }

  async function associate(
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
  ) {
    const workspace = await ctx.workspaces.create({ path: project.root });
    await renameWorkspaceDisplay(workspace, project.project?.name, project.id);
    const sessionId = await ctx.sessions.create({
      workspaceId: workspace.workspaceId,
      cwd: project.root,
    });
    await api("bind", {
      projectId: project.id,
      workspaceId: workspace.workspaceId,
      sessionId,
    });
    if (prompt) {
      const text = project.project
        ? buildBidStartupPrompt({
            ...project.project,
            vaultName: project.vaultName ?? null,
            tenders: project.project.tenders ?? [],
          })
        : t("startup");
      await send(sessionId, text);
    }
    await openReview(sessionId);
  }

  function Icon() {
    return h(
      "svg",
      {
        viewBox: "0 0 24 24",
        width: 20,
        height: 20,
        fill: "none",
        stroke: "currentColor",
        strokeWidth: 1.5,
        "aria-hidden": true,
      },
      h("path", { d: "M6 3h8l4 4v14H6zM14 3v5h4M9 13l2 2 4-5" }),
    );
  }

  return {
    React,
    h,
    ctx,
    panelId: config.panelId,
    t,
    hasStoredEdits,
    navigate,
    openGlobalOutlineEditor,
    outlineStatusMeta,
    api,
    useResource,
    useProjectAutoRefresh,
    useAction,
    actionStatus,
    resourceStatus,
    useInlineDelete,
    renderDeleteConfirm,
    useBuffers,
    chooseFiles,
    FilePicker,
    SelectedFileChips,
    InlineAiAskForm,
    OutlineConfirmMissingBanner,
    send,
    openReview,
    NavigationCommit,
    renameWorkspaceDisplay,
    associate,
    Icon,
  };
}
