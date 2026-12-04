import {
  addOutlineNode,
  canonicalOutlineDigest,
  deleteOutlineNode,
  indentOutlineNode,
  moveOutlineNode,
  outdentOutlineNode,
  updateOutlineNode,
  type MandatoryKbPolicyItem,
  type OutlineConfirmationStatus,
  type OutlineDocument,
  type OutlineEvidenceBinding,
  type OutlineNode,
  type OutlineNodeKind,
} from "../../../core/bid/outline.js";
import type { KbExclusionRecord } from "../../../core/bid/project.js";
import {
  applyOutlineDraftEdit,
  bindEvidenceToNode,
  buildMandatoryKbMountPrompt,
  buildOutlineRevisionPrompt,
  buildOutlineView,
  canDeleteOutlineNode,
  canIndentOutlineNode,
  canMoveOutlineNode,
  canOutdentOutlineNode,
  createOutlineNodeId,
  filterOutlineRows,
  outlineFilterCounts,
  reconcileOutlineSaveResult,
  reconcileOutlineServerPayload,
  resolveOutlinePrimaryAction,
  runOutlineConfirmFlow,
  unbindEvidenceFromNode,
  type MandatoryKbStatusItem,
  type OutlineKbRecordSummary,
  type OutlineRowFilter,
  type OutlineRowView,
} from "../../../workbench/outline.js";
import type { ClientRuntime, DictionaryKey, OutlineGetResponse } from "./types.js";

/** Create full-width OutlineEditor component bound to the shared client runtime. */
export function createOutlineEditor(rt: ClientRuntime) {
  const {
    React,
    h,
    t,
    outlineStatusMeta,
    api,
    useResource,
    useProjectAutoRefresh,
    useAction,
    actionStatus,
    resourceStatus,
    useInlineDelete,
    FilePicker,
    send,
    openReview,
  } = rt;

  function OutlineEditor(props: {
    projectId: string;
    focusNodeId: string | null;
    onBackToProjects(): void;
    onReloadOverview(): void;
  }) {
    const [reloadTick, setReloadTick] = React.useState(0);
    const resource = useResource<OutlineGetResponse>(
      (signal) =>
        api("outline_get", { projectId: props.projectId }, signal),
      [props.projectId, reloadTick],
    );
    const action = useAction();
    const deleteConfirm = useInlineDelete();
    const [draftOutline, setDraftOutline] =
      React.useState<OutlineDocument | null>(null);
    const [baselineOutline, setBaselineOutline] =
      React.useState<OutlineDocument | null>(null);
    const [serverRevision, setServerRevision] = React.useState("");
    const [undoStack, setUndoStack] = React.useState<OutlineDocument[]>(
      [],
    );
    const [redoStack, setRedoStack] = React.useState<OutlineDocument[]>(
      [],
    );
    const [activeVolume, setActiveVolume] = React.useState("");
    const [filter, setFilter] = React.useState<OutlineRowFilter>("all");
    const [query, setQuery] = React.useState("");
    const [selectedNodeId, setSelectedNodeId] = React.useState<
      string | null
    >(props.focusNodeId);
    const [collapsedIds, setCollapsedIds] = React.useState<string[]>([]);
    const [showAddVolume, setShowAddVolume] = React.useState(false);
    const [newVolumeName, setNewVolumeName] = React.useState("");
    const [confirmMissing, setConfirmMissing] = React.useState(false);
    const [conflictError, setConflictError] = React.useState("");
    const [selectedKbId, setSelectedKbId] = React.useState("");
    const [kbRecordsOverride, setKbRecordsOverride] = React.useState<
      OutlineKbRecordSummary[] | null
    >(null);
    const [mandatoryOverride, setMandatoryOverride] = React.useState<{
      mandatoryKbEntries: MandatoryKbPolicyItem[];
      kbExclusions: KbExclusionRecord[];
      validExcludedKbIds: string[];
    } | null>(null);
    const [excludingKbId, setExcludingKbId] = React.useState<string | null>(
      null,
    );
    const [excludeReason, setExcludeReason] = React.useState("");
    const [uploadFiles, setUploadFiles] = React.useState<
      Array<{ path: string; name: string }>
    >([]);
    const [saveToKb, setSaveToKb] = React.useState(true);
    const [kbUploadTitle, setKbUploadTitle] = React.useState("");
    const [kbUploadType, setKbUploadType] = React.useState("资质证书");
    const [kbUploadValidUntil, setKbUploadValidUntil] = React.useState("");
    const [promotingRef, setPromotingRef] = React.useState<string | null>(
      null,
    );
    const [promoteTitle, setPromoteTitle] = React.useState("");
    const [promoteType, setPromoteType] = React.useState("资质证书");
    const [promoteValidUntil, setPromoteValidUntil] = React.useState("");
    const [showMoreActions, setShowMoreActions] = React.useState(false);
    const [reqPickerOpen, setReqPickerOpen] = React.useState(false);
    const [reqSearch, setReqSearch] = React.useState("");
    const [lightbox, setLightbox] = React.useState<{
      title: string;
      images: string[];
      index: number;
      rawHref?: string;
    } | null>(null);
    const [aiInstruction, setAiInstruction] = React.useState("");
    const [mountingKbIds, setMountingKbIds] = React.useState<
      Record<string, number>
    >({});
    const [titleDraft, setTitleDraft] = React.useState<{
      id: string;
      value: string;
    } | null>(null);
    const loadedRevisionRef = React.useRef("");
    const loadedProjectIdRef = React.useRef("");
    const forceSyncRef = React.useRef(false);
    const localEditSeqRef = React.useRef(0);
    const syncedEditSeqRef = React.useRef(0);
    const editorStateRef = React.useRef<{
      serverRevision: string;
      baselineOutline: OutlineDocument | null;
      draftOutline: OutlineDocument | null;
      undoStack: OutlineDocument[];
      redoStack: OutlineDocument[];
      conflictError: string;
      confirmMissing: boolean;
      isDirty: boolean;
    }>({
      serverRevision: "",
      baselineOutline: null,
      draftOutline: null,
      undoStack: [],
      redoStack: [],
      conflictError: "",
      confirmMissing: false,
      isDirty: false,
    });

    const payload =
      resource.state.kind === "value" &&
      "projectKind" in resource.state.value
        ? resource.state.value
        : null;

    const syncFromPayload = (nextPayload: Extract<
      OutlineGetResponse,
      { projectKind: "project" }
    >) => {
      setServerRevision(nextPayload.revision);
      loadedRevisionRef.current = nextPayload.revision;
      loadedProjectIdRef.current = nextPayload.projectId;
      syncedEditSeqRef.current = localEditSeqRef.current;
      forceSyncRef.current = false;
      setKbRecordsOverride(nextPayload.kbRecords);
      setMandatoryOverride(null);
      setExcludingKbId(null);
      setExcludeReason("");
      if (nextPayload.outline.kind === "value") {
        setBaselineOutline(nextPayload.outline.outline);
        setDraftOutline(nextPayload.outline.outline);
        setActiveVolume((prev) =>
          nextPayload.outline.kind === "value" &&
          nextPayload.outline.outline.volumes.some((v) => v.name === prev)
            ? prev
            : (nextPayload.outline.kind === "value"
                ? nextPayload.outline.outline.volumes[0]?.name
                : undefined) ?? "",
        );
      } else {
        setBaselineOutline(null);
        setDraftOutline(null);
      }
      setUndoStack([]);
      setRedoStack([]);
      setConflictError("");
      setConfirmMissing(false);
    };

    const isDirty = Boolean(
      draftOutline &&
        (!baselineOutline ||
          canonicalOutlineDigest(baselineOutline) !==
            canonicalOutlineDigest(draftOutline)),
    );
    editorStateRef.current = {
      serverRevision,
      baselineOutline,
      draftOutline,
      undoStack,
      redoStack,
      conflictError,
      confirmMissing,
      isDirty,
    };

    React.useEffect(() => {
      if (!payload) return;
      const sameProject =
        loadedProjectIdRef.current === payload.projectId;
      if (sameProject && loadedRevisionRef.current === payload.revision)
        return;
      if (
        !sameProject ||
        !loadedRevisionRef.current ||
        forceSyncRef.current
      ) {
        syncFromPayload(payload);
        return;
      }
      setKbRecordsOverride(payload.kbRecords);
      setMandatoryOverride(null);
      const reconciled = reconcileOutlineServerPayload({
        current: editorStateRef.current,
        incoming: payload,
        sentSeq: syncedEditSeqRef.current,
        currentSeq: localEditSeqRef.current,
        isDirtyNow: editorStateRef.current.isDirty,
        serverMutatedOutline: false,
        conflictMessage: t("outlineConflictBanner"),
      });
      loadedRevisionRef.current = payload.revision;
      if (reconciled.action === "sync_all") {
        syncFromPayload(payload);
      } else if (reconciled.action === "keep_draft_advance_rev") {
        setServerRevision(reconciled.state.serverRevision);
      } else {
        setConflictError(reconciled.state.conflictError);
      }
    }, [payload]);

    React.useEffect(() => {
      setUploadFiles([]);
      setKbUploadTitle("");
      setKbUploadValidUntil("");
      setPromotingRef(null);
      setSelectedKbId("");
      setShowMoreActions(false);
      setReqPickerOpen(false);
      setReqSearch("");
      setAiInstruction("");
      setTitleDraft(null);
      deleteConfirm.reset();
    }, [selectedNodeId]);

    React.useEffect(() => {
      if (!lightbox) return;
      const onKeyDown = (event: KeyboardEvent) => {
        if (event.key === "Escape") setLightbox(null);
      };
      window.addEventListener("keydown", onKeyDown);
      return () => window.removeEventListener("keydown", onKeyDown);
    }, [lightbox]);

    React.useEffect(() => {
      if (props.focusNodeId && draftOutline) {
        const target = draftOutline.nodes.find(
          (node) => node.id === props.focusNodeId,
        );
        if (target) {
          setSelectedNodeId(target.id);
          setActiveVolume(target.volume);
        }
      }
    }, [props.focusNodeId, draftOutline?.nodes.length]);

    useProjectAutoRefresh({
      enabled: !isDirty && Boolean(props.projectId),
      projectId: props.projectId,
      initialStamp: payload?.projectStamp,
      onChange: resource.reload,
    });

    React.useEffect(() => {
      try {
        if (isDirty) sessionStorage.setItem("seal:outline-dirty", "1");
        else sessionStorage.removeItem("seal:outline-dirty");
      } catch {
        /* Ignore storage errors. */
      }
      const warn = (event: BeforeUnloadEvent) => {
        if (isDirty) {
          event.preventDefault();
          event.returnValue = "";
        }
      };
      window.addEventListener("beforeunload", warn);
      return () => {
        window.removeEventListener("beforeunload", warn);
        try {
          sessionStorage.removeItem("seal:outline-dirty");
        } catch {
          /* Ignore storage errors. */
        }
      };
    }, [isDirty]);

    React.useEffect(() => {
      setMountingKbIds({});
    }, [props.projectId]);

    React.useEffect(() => {
      const entries =
        mandatoryOverride?.mandatoryKbEntries ?? payload?.mandatoryKbEntries;
      if (!entries) return;
      const activeKeys = Object.keys(mountingKbIds);
      if (activeKeys.length === 0) return;
      const boundKbIds = new Set<string>();
      if (payload?.outline.kind === "value") {
        for (const node of payload.outline.outline.nodes) {
          if (!node.included) continue;
          for (const ev of node.evidence ?? []) {
            if (ev.source === "kb") boundKbIds.add(ev.ref);
          }
        }
      }
      const excludedIds = new Set(
        mandatoryOverride?.validExcludedKbIds ??
          payload?.validExcludedKbIds ??
          [],
      );
      const entryById = new Map(entries.map((entry) => [entry.id, entry]));
      const completed = activeKeys.filter((id) => {
        const entry = entryById.get(id);
        return (
          !entry ||
          !entry.eligible ||
          excludedIds.has(id) ||
          boundKbIds.has(id)
        );
      });
      if (completed.length === 0) return;
      setMountingKbIds((prev) => {
        const next = { ...prev };
        for (const id of completed) delete next[id];
        return next;
      });
      props.onReloadOverview();
    }, [
      mandatoryOverride,
      payload?.mandatoryKbEntries,
      payload?.validExcludedKbIds,
      payload?.outline,
      mountingKbIds,
    ]);

    React.useEffect(() => {
      const now = Date.now();
      const activeIds = Object.entries(mountingKbIds).filter(
        ([, startedAt]) => now - startedAt < 180_000,
      );
      if (activeIds.length === 0) {
        if (Object.keys(mountingKbIds).length > 0) setMountingKbIds({});
        return;
      }
      const timer = window.setInterval(() => {
        const tNow = Date.now();
        setMountingKbIds((prev) => {
          const next: Record<string, number> = {};
          for (const [id, startedAt] of Object.entries(prev)) {
            if (tNow - startedAt < 180_000) next[id] = startedAt;
          }
          return Object.keys(next).length === Object.keys(prev).length
            ? prev
            : next;
        });
        resource.reload();
      }, 3000);
      return () => window.clearInterval(timer);
    }, [mountingKbIds, resource.reload]);

    const commitEdit = (
      nextOrUpdater:
        | OutlineDocument
        | ((live: OutlineDocument) => OutlineDocument),
    ) => {
      const liveState = editorStateRef.current;
      if (!liveState.draftOutline) return;
      const transitioned = applyOutlineDraftEdit(
        liveState,
        nextOrUpdater,
      );
      localEditSeqRef.current += 1;
      editorStateRef.current = {
        ...liveState,
        ...transitioned,
        isDirty: Boolean(
          transitioned.draftOutline &&
            (!liveState.baselineOutline ||
              canonicalOutlineDigest(liveState.baselineOutline) !==
                canonicalOutlineDigest(transitioned.draftOutline)),
        ),
      };
      setUndoStack(transitioned.undoStack);
      setRedoStack(transitioned.redoStack);
      setDraftOutline(transitioned.draftOutline);
      setConflictError(transitioned.conflictError);
      setConfirmMissing(transitioned.confirmMissing);
      deleteConfirm.reset();
    };

    const undo = () => {
      if (!draftOutline || undoStack.length === 0) return;
      localEditSeqRef.current += 1;
      const prev = undoStack[undoStack.length - 1];
      setUndoStack((stack) => stack.slice(0, -1));
      setRedoStack((stack) => [...stack, draftOutline]);
      setDraftOutline(prev);
      deleteConfirm.reset();
    };

    const redo = () => {
      if (!draftOutline || redoStack.length === 0) return;
      localEditSeqRef.current += 1;
      const next = redoStack[redoStack.length - 1];
      setRedoStack((stack) => stack.slice(0, -1));
      setUndoStack((stack) => [...stack, draftOutline]);
      setDraftOutline(next);
      deleteConfirm.reset();
    };

    if (resource.state.kind !== "value") return resourceStatus(resource);
    if ("kind" in resource.state.value && resource.state.value.kind === "not_project") {
      return h(
        "div",
        { className: "seal-card seal-stack" },
        h("p", { className: "seal-muted" }, t("noProject")),
        h(
          "button",
          { type: "button", onClick: props.onBackToProjects },
          t("backToProjects"),
        ),
      );
    }
    if (!payload) return null;

    const leaveWithGuard = (fn: () => void) => {
      if (!isDirty || window.confirm(t("leave"))) {
        try {
          sessionStorage.removeItem("seal:outline-dirty");
        } catch {
          /* Ignore storage errors. */
        }
        fn();
      }
    };

    const createBlankOutline = () => {
      localEditSeqRef.current += 1;
      const initial: OutlineDocument = {
        format: "seal-outline-1",
        volumes: [{ name: "投标文件" }],
        nodes: [],
      };
      setDraftOutline(initial);
      setActiveVolume("投标文件");
      setUndoStack([]);
      setRedoStack([]);
    };

    if (!draftOutline) {
      return h(
        "section",
        { className: "seal-stack" },
        h(
          "div",
          { className: "seal-outline-topbar" },
          h(
            "div",
            { className: "seal-row" },
            payload.binding?.sessionId &&
              h(
                "button",
                {
                  type: "button",
                  className: "seal-btn-sm",
                  onClick: () =>
                    void openReview(payload.binding!.sessionId!),
                },
                t("backToSession"),
              ),
            h(
              "button",
              {
                type: "button",
                className: "seal-btn-sm",
                onClick: props.onBackToProjects,
              },
              t("backToProjects"),
            ),
            h("strong", null, payload.project.name),
          ),
          h(
            "button",
            {
              type: "button",
              className: "seal-btn-sm",
              onClick: () => {
                forceSyncRef.current = true;
                loadedRevisionRef.current = "";
                setReloadTick((v) => v + 1);
              },
            },
            t("refresh"),
          ),
        ),
        payload.outline.kind === "error" &&
          h(
            "p",
            { className: "seal-error", role: "alert" },
            payload.outline.reason,
          ),
        h(
          "div",
          { className: "seal-empty-hero" },
          h("h2", null, t("outlineEditorTitle")),
          h("p", { className: "seal-muted" }, t("outlineNoOutlineYet")),
          h(
            "button",
            {
              type: "button",
              className: "seal-btn-primary",
              onClick: createBlankOutline,
            },
            t("outlineCreateBlank"),
          ),
        ),
      );
    }

    const activeKbRecords = kbRecordsOverride ?? payload.kbRecords;
    const activeMandatoryEntries =
      mandatoryOverride?.mandatoryKbEntries ??
      payload.mandatoryKbEntries ??
      [];
    const activeKbExclusions =
      mandatoryOverride?.kbExclusions ?? payload.kbExclusions ?? [];
    const activeValidExcludedKbIds = new Set(
      mandatoryOverride?.validExcludedKbIds ??
        payload.validExcludedKbIds ??
        [],
    );
    const liveConfirmationStatus: OutlineConfirmationStatus =
      isDirty && payload.view.confirmationStatus === "confirmed"
        ? "stale"
        : payload.view.confirmationStatus;
    const liveView = buildOutlineView({
      outlineState: { kind: "value", outline: draftOutline },
      confirmationStatus: liveConfirmationStatus,
      confirmedAt:
        liveConfirmationStatus === "confirmed"
          ? payload.view.confirmedAt
          : null,
      baselineOutline,
      requirements: payload.requirements,
      kbRecords: activeKbRecords,
      materials: payload.materials,
      c17Issues: payload.view.c17Issues,
      mandatoryKbEntries: activeMandatoryEntries,
      kbExclusions: activeKbExclusions,
      validExcludedKbIds: activeValidExcludedKbIds,
    });
    const volumeName = draftOutline.volumes.some(
      (v) => v.name === activeVolume,
    )
      ? activeVolume
      : (draftOutline.volumes[0]?.name ?? "");
    const filterCounts = outlineFilterCounts(liveView.rows, volumeName);
    const filteredRows = filterOutlineRows(liveView.rows, {
      query,
      filter,
      volume: volumeName,
    });
    const collapsedSet = new Set(collapsedIds);
    const filteringActive = Boolean(query.trim()) || filter !== "all";
    const visibleRows = filteringActive
      ? filteredRows
      : (() => {
          const rowMap = new Map(
            filteredRows.map((row) => [row.id, row]),
          );
          return filteredRows.filter((row) => {
            let parentId = row.parentId;
            while (parentId !== null) {
              if (collapsedSet.has(parentId)) return false;
              parentId = rowMap.get(parentId)?.parentId ?? null;
            }
            return true;
          });
        })();
    const navRows = filterOutlineRows(liveView.rows, {
      query,
      filter: "all",
      volume: volumeName,
    });
    const selectedRow: OutlineRowView | null =
      selectedNodeId !== null
        ? (liveView.rows.find((row) => row.id === selectedNodeId) ?? null)
        : null;

    const statusMeta = outlineStatusMeta({
      kind: "value",
      confirmationStatus: liveView.confirmationStatus,
      confirmedAt: liveView.confirmedAt,
      ...liveView.summary,
    });

    const saveDraftOutline = async (): Promise<
      Extract<OutlineGetResponse, { projectKind: "project" }>
    > => {
      const sentSeq = localEditSeqRef.current;
      try {
        const saved = await api<
          Extract<OutlineGetResponse, { projectKind: "project" }>
        >("outline_save", {
          projectId: props.projectId,
          expectedRevision: serverRevision,
          volumes: draftOutline.volumes,
          nodes: draftOutline.nodes,
        });
        const reconciled = reconcileOutlineSaveResult(
          {
            serverRevision,
            baselineOutline,
            draftOutline,
            undoStack,
            redoStack,
            conflictError,
            confirmMissing,
          },
          saved,
          sentSeq,
          localEditSeqRef.current,
        );
        if (reconciled.syncedDraft) {
          syncFromPayload(saved);
        } else {
          setServerRevision(reconciled.state.serverRevision);
          loadedRevisionRef.current = reconciled.state.serverRevision;
          setBaselineOutline(reconciled.state.baselineOutline);
          setConflictError(reconciled.state.conflictError);
        }
        props.onReloadOverview();
        return saved;
      } catch (error) {
        const msg = error instanceof Error ? error.message : String(error);
        if (msg.includes("版本冲突")) setConflictError(msg);
        throw error;
      }
    };

    const executeConfirmOutline = () =>
      action.run(
        () =>
          runOutlineConfirmFlow({
            getEditSeq: () => localEditSeqRef.current,
            isDirty,
            initialRevision: serverRevision,
            saveDraft: saveDraftOutline,
            confirmOutline: (expectedRevision) =>
              api<{
                confirmed: boolean;
                digest: string;
                confirmedAt: string;
                prompt: string;
              }>("outline_confirm", {
                projectId: props.projectId,
                expectedRevision,
              }),
            onConfirmFinished: () => setConfirmMissing(false),
            onClearDirty: () => {
              try {
                sessionStorage.removeItem("seal:outline-dirty");
              } catch {
                /* Ignore storage errors. */
              }
            },
            onReloadOverview: props.onReloadOverview,
            sessionId: payload.binding?.sessionId ?? null,
            sendPrompt: (sid, prompt) => send(sid, prompt),
            openReview: (sid) => openReview(sid),
            onReloadUnbound: () => {
              forceSyncRef.current = true;
              loadedRevisionRef.current = "";
              setReloadTick((v) => v + 1);
            },
          }),
        t("sent"),
      );

    const levelLabel = (level: number) =>
      t(`outlineLevel${Math.min(6, Math.max(1, level))}` as DictionaryKey);

    const kindLabel = (kind: OutlineNodeKind) =>
      kind === "template"
        ? t("outlineKindTemplate")
        : kind === "authored"
          ? t("outlineKindAuthored")
          : t("outlineKindAttachment");

    const addNodeHelper = (opts: {
      parentId: string | null;
      level: number;
      afterNodeId?: string;
      title?: string;
      kind?: OutlineNodeKind;
      requirementIds?: string[];
    }) => {
      const existingIds = new Set(draftOutline.nodes.map((n) => n.id));
      const newId = createOutlineNodeId(existingIds, "sec");
      const targetVolume =
        volumeName || draftOutline.volumes[0]?.name || "投标文件";
      const volumes =
        draftOutline.volumes.length > 0
          ? draftOutline.volumes
          : [{ name: targetVolume }];
      const newNode: OutlineNode = {
        id: newId,
        volume: targetVolume,
        parentId: opts.parentId,
        level: Math.min(6, Math.max(1, opts.level)),
        title: opts.title ?? "新增章节",
        kind: opts.kind ?? "authored",
        included: true,
        ...(opts.requirementIds
          ? { requirementIds: opts.requirementIds }
          : {}),
      };
      const next = addOutlineNode(
        { ...draftOutline, volumes },
        newNode,
        {
          parentId: opts.parentId,
          ...(opts.afterNodeId ? { afterNodeId: opts.afterNodeId } : {}),
          updatedBy: "human",
        },
      );
      commitEdit(next);
      setSelectedNodeId(newId);
      if (opts.parentId) {
        setCollapsedIds((prev) =>
          prev.filter((id) => id !== opts.parentId),
        );
      }
    };

    const allRequirements =
      payload.requirements.kind === "value"
        ? [...payload.requirements.items].sort(
            (a, b) => Number(b.mustRespond) - Number(a.mustRespond),
          )
        : [];
    const coveredReqIds = new Set<string>();
    for (const node of draftOutline.nodes) {
      if (!node.included) continue;
      for (const reqId of node.requirementIds ?? []) {
        coveredReqIds.add(reqId);
      }
    }

    const canSyncToKb = Boolean(payload.project.vaultId);
    const kbTypeOptions = [
      "资质证书",
      "营业执照",
      "认证证书",
      "人员证书",
      "财务审计",
      "业绩合同",
      "其他",
    ];

    const applyReconciledServerPayload = (opts: {
      res: Extract<OutlineGetResponse, { projectKind: "project" }>;
      sentSeq: number;
      isDirtyNow: boolean;
      serverMutatedOutline: boolean;
      onKeepDraft?: () => void;
    }) => {
      const reconciled = reconcileOutlineServerPayload({
        current: editorStateRef.current,
        incoming: opts.res,
        sentSeq: opts.sentSeq,
        currentSeq: localEditSeqRef.current,
        isDirtyNow: opts.isDirtyNow,
        serverMutatedOutline: opts.serverMutatedOutline,
        conflictMessage: t("outlineConflictBanner"),
      });
      if (reconciled.action === "sync_all") {
        syncFromPayload(opts.res);
      } else if (reconciled.action === "keep_draft_advance_rev") {
        setServerRevision(reconciled.state.serverRevision);
        editorStateRef.current = {
          ...editorStateRef.current,
          serverRevision: reconciled.state.serverRevision,
        };
        loadedRevisionRef.current = opts.res.revision;
        opts.onKeepDraft?.();
      } else {
        setConflictError(reconciled.state.conflictError);
      }
    };

    const handleVerifyKbRecord = (
      kbId: string,
      expectedKbRevision: string,
    ) =>
      action.run(async () => {
        const sentSeq = localEditSeqRef.current;
        const res = await api<
          Extract<OutlineGetResponse, { projectKind: "project" }>
        >("outline_verify_kb", {
          projectId: props.projectId,
          kbId,
          expectedKbRevision,
        });
        setKbRecordsOverride(res.kbRecords);
        applyReconciledServerPayload({
          res,
          sentSeq,
          isDirtyNow: editorStateRef.current.isDirty,
          serverMutatedOutline: false,
        });
        props.onReloadOverview();
      }, t("outlineKbVerifiedNotice"));

    const runMandatoryKbAction = (
      op: "outline_exclude_kb" | "outline_restore_kb",
      kbId: string,
      reason?: string,
      options?: { unbindFromOutline?: boolean },
    ) =>
      action.run(
        async () => {
          if (
            options?.unbindFromOutline &&
            editorStateRef.current.isDirty
          ) {
            throw new Error(t("mandatoryKbSaveBeforeAction"));
          }
          const sentSeq = localEditSeqRef.current;
          const res = await api<
            Extract<OutlineGetResponse, { projectKind: "project" }>
          >(op, {
            projectId: props.projectId,
            expectedRevision: editorStateRef.current.serverRevision,
            kbId,
            ...(reason !== undefined ? { reason } : {}),
            ...(options?.unbindFromOutline
              ? { unbindFromOutline: true }
              : {}),
          });
          applyReconciledServerPayload({
            res,
            sentSeq,
            isDirtyNow: editorStateRef.current.isDirty,
            serverMutatedOutline: Boolean(options?.unbindFromOutline),
          });
          setKbRecordsOverride(res.kbRecords);
          setMandatoryOverride({
            mandatoryKbEntries: res.mandatoryKbEntries ?? [],
            kbExclusions: res.kbExclusions ?? [],
            validExcludedKbIds: res.validExcludedKbIds ?? [],
          });
          setExcludingKbId(null);
          setExcludeReason("");
          props.onReloadOverview();
          resource.reload();
        },
        op === "outline_exclude_kb"
          ? t("mandatoryKbExcludedToast")
          : t("mandatoryKbRestored"),
      );

    const handleAiMountMandatoryKb = (item: MandatoryKbStatusItem) =>
      action.run(async () => {
        if (editorStateRef.current.isDirty) {
          throw new Error(t("mandatoryKbSaveBeforeAction"));
        }
        const targetSessionId = payload.binding?.sessionId;
        if (!targetSessionId) {
          throw new Error(t("mandatoryKbNoSession"));
        }
        const prompt = buildMandatoryKbMountPrompt(item, {
          projectName: payload.project.name,
        });
        await send(targetSessionId, prompt);
        setMountingKbIds((prev) => ({ ...prev, [item.id]: Date.now() }));
      }, t("mandatoryKbAiMountSent"));

    const handleUploadMaterial = (nodeId: string, defaultTitle?: string) =>
      action.run(async () => {
        const targetFile = uploadFiles[0]?.path;
        if (!targetFile) throw new Error("请选择要上传的本地材料文件");
        const sentSeq = localEditSeqRef.current;
        const nodeOnDisk = Boolean(
          editorStateRef.current.baselineOutline?.nodes.some(
            (node) => node.id === nodeId,
          ),
        );
        const persistDirectly =
          !editorStateRef.current.isDirty && nodeOnDisk;
        const syncKbNow = canSyncToKb && saveToKb;
        try {
          const res = await api<
            {
              binding: OutlineEvidenceBinding;
              syncedKbId?: string;
            } & Extract<OutlineGetResponse, { projectKind: "project" }>
          >("outline_upload_material", {
            projectId: props.projectId,
            expectedRevision: editorStateRef.current.serverRevision,
            filePath: targetFile,
            ...(persistDirectly ? { nodeId } : {}),
            ...(syncKbNow
              ? {
                  saveToKb: true,
                  kbTitle:
                    kbUploadTitle.trim() ||
                    defaultTitle ||
                    uploadFiles[0]?.name,
                  kbType: kbUploadType,
                  ...(kbUploadValidUntil.trim()
                    ? { kbValidUntil: kbUploadValidUntil.trim() }
                    : {}),
                }
              : {}),
          });
          setUploadFiles([]);
          setKbUploadTitle("");
          setKbUploadValidUntil("");
          setKbRecordsOverride(res.kbRecords);
          applyReconciledServerPayload({
            res,
            sentSeq,
            isDirtyNow: editorStateRef.current.isDirty,
            serverMutatedOutline: persistDirectly,
            onKeepDraft: !persistDirectly
              ? () => {
                  commitEdit((live) =>
                    bindEvidenceToNode(live, nodeId, res.binding, {
                      updatedBy: "human",
                    }),
                  );
                }
              : undefined,
          });
          props.onReloadOverview();
        } catch (error) {
          const msg =
            error instanceof Error ? error.message : String(error);
          if (msg.includes("版本冲突")) setConflictError(msg);
          throw error;
        }
      }, canSyncToKb && saveToKb ? t("outlinePromotedToKbNotice") : t("processed"));

    const handlePromoteMaterialToKb = (
      nodeId: string,
      materialRef: string,
      fallbackTitle: string,
    ) =>
      action.run(async () => {
        let effectiveRevision = editorStateRef.current.serverRevision;
        if (editorStateRef.current.isDirty) {
          const saveStartSeq = localEditSeqRef.current;
          const saved = await saveDraftOutline();
          if (localEditSeqRef.current !== saveStartSeq) {
            throw new Error(
              "保存期间大纲有新修改，已取消同步入库，请先保存后再重试。",
            );
          }
          effectiveRevision = saved.revision;
        }
        const sentSeq = localEditSeqRef.current;
        try {
          const res = await api<
            { syncedKbId?: string } & Extract<
              OutlineGetResponse,
              { projectKind: "project" }
            >
          >("outline_promote_material_to_kb", {
            projectId: props.projectId,
            expectedRevision: effectiveRevision,
            nodeId,
            materialRef,
            kbTitle: promoteTitle.trim() || fallbackTitle,
            kbType: promoteType,
            ...(promoteValidUntil.trim()
              ? { kbValidUntil: promoteValidUntil.trim() }
              : {}),
          });
          setPromotingRef(null);
          setPromoteTitle("");
          setPromoteValidUntil("");
          setKbRecordsOverride(res.kbRecords);
          applyReconciledServerPayload({
            res,
            sentSeq,
            isDirtyNow: false,
            serverMutatedOutline: true,
          });
          props.onReloadOverview();
        } catch (error) {
          const msg =
            error instanceof Error ? error.message : String(error);
          if (msg.includes("版本冲突")) setConflictError(msg);
          throw error;
        }
      }, t("outlinePromotedToKbNotice"));

    const handleAddVolume = () => {
      const trimmed = newVolumeName.trim();
      if (!trimmed) return;
      if (draftOutline.volumes.some((v) => v.name === trimmed)) return;
      commitEdit({
        ...draftOutline,
        volumes: [...draftOutline.volumes, { name: trimmed }],
      });
      setActiveVolume(trimmed);
      setNewVolumeName("");
      setShowAddVolume(false);
    };

    const nowIso = new Date().toISOString();
    const selectedLocked = Boolean(
      selectedRow?.lockedTemplate && !selectedRow?.optional,
    );
    const missingRows = liveView.rows.filter(
      (r) => r.included && r.resolvedMaterialStatus === "missing",
    );

    const renderMandatoryExcludeButton = (
      itemId: string,
      isExcludingThis: boolean,
      label: string,
    ) =>
      h(
        "button",
        {
          type: "button",
          className: "seal-btn-sm",
          disabled: action.busy,
          onClick: () => {
            setExcludingKbId(isExcludingThis ? null : itemId);
            setExcludeReason("");
          },
        },
        label,
      );

    return h(
      "section",
      { className: "seal-stack" },
      h(
        "div",
        { className: "seal-outline-topbar" },
        h(
          "div",
          { className: "seal-row" },
          payload.binding?.sessionId &&
            h(
              "button",
              {
                type: "button",
                className: "seal-btn-sm",
                onClick: () =>
                  leaveWithGuard(
                    () => void openReview(payload.binding!.sessionId!),
                  ),
              },
              t("backToSession"),
            ),
          h(
            "button",
            {
              type: "button",
              className: "seal-btn-sm",
              onClick: () => leaveWithGuard(props.onBackToProjects),
            },
            t("backToProjects"),
          ),
          h("strong", null, payload.project.name),
          h("span", { className: statusMeta.className }, statusMeta.label),
        ),
        h(
          "div",
          { className: "seal-row" },
          isDirty &&
            h(
              "span",
              { className: "seal-badge seal-badge-warn" },
              t("outlineUnsaved"),
            ),
          h(
            "button",
            {
              type: "button",
              className: "seal-btn-sm",
              disabled: undoStack.length === 0 || action.busy,
              onClick: undo,
            },
            t("outlineUndo"),
          ),
          h(
            "button",
            {
              type: "button",
              className: "seal-btn-sm",
              disabled: redoStack.length === 0 || action.busy,
              onClick: redo,
            },
            t("outlineRedo"),
          ),
          h(
            "button",
            {
              type: "button",
              className: "seal-btn-sm",
              disabled: !isDirty || action.busy,
              onClick: () =>
                action.run(() => saveDraftOutline(), t("outlineSaved")),
            },
            t("outlineSave"),
          ),
          (() => {
            const fullPrimaryAction = resolveOutlinePrimaryAction({
              kind: liveView.kind,
              includedNodes: liveView.summary.includedNodes,
              confirmationStatus: liveView.confirmationStatus,
              hasDrafts: payload.project.drafts.length > 0,
              surface: "full_editor",
              isDirty,
            });
            return h(
              "button",
              {
                type: "button",
                className: "seal-btn-primary seal-btn-sm",
                disabled: action.busy || !fullPrimaryAction,
                onClick: () => {
                  if (
                    fullPrimaryAction?.warnMissingMaterials &&
                    liveView.summary.missingMaterials > 0
                  ) {
                    setConfirmMissing(true);
                  } else {
                    void executeConfirmOutline();
                  }
                },
              },
              t(
                fullPrimaryAction?.mode === "start_draft"
                  ? "outlineStartDraft"
                  : fullPrimaryAction?.mode === "reconfirm" ||
                      payload.project.drafts.length > 0
                    ? "outlineReconfirm"
                    : "outlineConfirmStart",
              ),
            );
          })(),
        ),
      ),
      conflictError &&
        h(
          "div",
          { className: "seal-callout seal-callout-warn", role: "alert" },
          h(
            "div",
            { className: "seal-callout-body" },
            h("strong", null, conflictError),
            h("span", { className: "seal-small" }, t("outlineConflictBanner")),
          ),
          h(
            "button",
            {
              type: "button",
              className: "seal-btn-sm",
              onClick: () => {
                forceSyncRef.current = true;
                loadedRevisionRef.current = "";
                setReloadTick((v) => v + 1);
              },
            },
            t("outlineReloadLatest"),
          ),
        ),
      confirmMissing &&
        h(rt.OutlineConfirmMissingBanner, {
          missingCount: liveView.summary.missingMaterials,
          busy: action.busy,
          onConfirmAnyway: () => void executeConfirmOutline(),
          cancelClassName: "seal-btn-sm",
          onCancel: () => {
            setConfirmMissing(false);
            setFilter("missing_material");
          },
        }),
      h(
        "div",
        { className: "seal-row seal-between" },
        h(
          "div",
          { className: "seal-segmented", role: "tablist" },
          ...draftOutline.volumes.map((vol) => {
            const volCount = liveView.rows.filter(
              (row) => row.volume === vol.name && row.included,
            ).length;
            return h(
              "button",
              {
                key: vol.name,
                type: "button",
                role: "tab",
                "aria-selected": volumeName === vol.name,
                onClick: () => {
                  setActiveVolume(vol.name);
                  setSelectedNodeId(null);
                },
              },
              `${vol.name} (${volCount})`,
            );
          }),
        ),
        h(
          "div",
          { className: "seal-row" },
          showAddVolume
            ? h(
                "div",
                { className: "seal-row" },
                h("input", {
                  value: newVolumeName,
                  placeholder: t("outlineVolumePlaceholder"),
                  style: { width: 200 },
                  onChange: (e: any) => setNewVolumeName(e.target.value),
                }),
                h(
                  "button",
                  {
                    type: "button",
                    className: "seal-btn-primary seal-btn-sm",
                    disabled: !newVolumeName.trim(),
                    onClick: handleAddVolume,
                  },
                  t("outlineAddVolumeConfirm"),
                ),
                h(
                  "button",
                  {
                    type: "button",
                    className: "seal-btn-ghost seal-btn-sm",
                    onClick: () => setShowAddVolume(false),
                  },
                  t("cancelDelete"),
                ),
              )
            : h(
                "button",
                {
                  type: "button",
                  className: "seal-btn-sm",
                  onClick: () => setShowAddVolume(true),
                },
                t("outlineAddVolume"),
              ),
        ),
      ),
      h(
        "div",
        { className: "seal-outline-filters", role: "group" },
        ...(
          [
            ["all", t("outlineFilterAll")],
            ["missing_material", t("outlineFilterMissing")],
            ...(filterCounts.needs_review > 0 || filter === "needs_review"
              ? ([["needs_review", t("outlineFilterNeedsReview")]] as const)
              : []),
            ...(filterCounts.uncovered_req > 0 || filter === "uncovered_req"
              ? ([["uncovered_req", t("outlineFilterUncovered")]] as const)
              : []),
            ...(filterCounts.excluded > 0 || filter === "excluded"
              ? ([["excluded", t("outlineFilterExcluded")]] as const)
              : []),
            ...(filterCounts.c17 > 0 || filter === "c17"
              ? ([["c17", t("outlineFilterC17")]] as const)
              : []),
          ] as ReadonlyArray<readonly [OutlineRowFilter, string]>
        ).map(([key, label]) =>
          h(
            "button",
            {
              key,
              type: "button",
              className: "seal-section-chip",
              "aria-pressed": filter === key,
              onClick: () => setFilter(key),
            },
            `${label} (${filterCounts[key]})`,
          ),
        ),
      ),
      actionStatus(action),
      liveView.mandatoryKb.length > 0 &&
        (() => {
          const unhandledCount = liveView.mandatoryKb.filter(
            (item) =>
              item.status === "missing" || item.status === "ineligible",
          ).length;
          return h(
            "section",
            { className: "seal-card seal-stack-sm" },
            h(
              "div",
              { className: "seal-row seal-between" },
              h("strong", null, t("mandatoryKbTitle")),
              h(
                "span",
                {
                  className: `seal-badge ${unhandledCount > 0 ? "seal-badge-warn" : "seal-badge-ok"}`,
                },
                unhandledCount > 0
                  ? `${t("mandatoryKbUnhandledCount")} ${unhandledCount}`
                  : t("mandatoryKbAllHandled"),
              ),
            ),
            h(
              "div",
              { className: "seal-stack-sm" },
              ...liveView.mandatoryKb.map((item) => {
                const statusClass =
                  item.status === "bound"
                    ? "seal-badge-ok"
                    : item.status === "excluded"
                      ? "seal-badge"
                      : "seal-badge-warn";
                const statusLabel =
                  item.status === "bound"
                    ? t("mandatoryKbBound")
                    : item.status === "excluded"
                      ? t("mandatoryKbExcluded")
                      : item.status === "ineligible"
                        ? t("mandatoryKbIneligible")
                        : t("mandatoryKbMissing");
                const isExcludingThis = excludingKbId === item.id;
                return h(
                  "div",
                  {
                    key: item.id,
                    className: "seal-card-compact seal-stack-sm",
                  },
                  h(
                    "div",
                    { className: "seal-row seal-between" },
                    h(
                      "div",
                      { className: "seal-row" },
                      h("strong", { className: "seal-small" }, item.title),
                      h(
                        "span",
                        { className: "seal-badge seal-badge-warn" },
                        t("badgeAlways"),
                      ),
                      item.kind === "material" &&
                        item.policy.reuseMode === "verbatim" &&
                        h(
                          "span",
                          { className: "seal-badge seal-badge-info" },
                          t("badgeVerbatim"),
                        ),
                      h(
                        "span",
                        { className: `seal-badge ${statusClass}` },
                        statusLabel,
                      ),
                    ),
                    h(
                      "div",
                      { className: "seal-row" },
                      item.status === "excluded"
                        ? h(
                            "button",
                            {
                              type: "button",
                              className: "seal-btn-sm",
                              disabled: action.busy,
                              onClick: () =>
                                void runMandatoryKbAction(
                                  "outline_restore_kb",
                                  item.id,
                                ),
                            },
                            t("mandatoryKbRestore"),
                          )
                        : item.status === "missing"
                          ? (() => {
                              const isMountingThis =
                                mountingKbIds[item.id] !== undefined;
                              return h(
                                React.Fragment,
                                null,
                                h(
                                  "button",
                                  {
                                    type: "button",
                                    className: "seal-btn-primary seal-btn-sm",
                                    disabled:
                                      action.busy ||
                                      !payload.binding?.sessionId ||
                                      isMountingThis,
                                    title: !payload.binding?.sessionId
                                      ? t("mandatoryKbNoSession")
                                      : undefined,
                                    onClick: () =>
                                      void handleAiMountMandatoryKb(item),
                                  },
                                  isMountingThis
                                    ? t("mandatoryKbAiMounting")
                                    : t("mandatoryKbAiMount"),
                                ),
                                renderMandatoryExcludeButton(
                                  item.id,
                                  isExcludingThis,
                                  t("mandatoryKbExclude"),
                                ),
                              );
                            })()
                          : item.status === "bound"
                            ? renderMandatoryExcludeButton(
                                item.id,
                                isExcludingThis,
                                t("mandatoryKbUnbindAndExclude"),
                              )
                            : renderMandatoryExcludeButton(
                                item.id,
                                isExcludingThis,
                                t("mandatoryKbExclude"),
                              ),
                    ),
                  ),
                  mountingKbIds[item.id] !== undefined &&
                    item.status === "missing" &&
                    h(
                      "span",
                      { className: "seal-small seal-muted" },
                      t("mandatoryKbAiMountingHint"),
                    ),
                  (item.policy.applyWhen ||
                    item.exclusionReason ||
                    item.ineligibleReason) &&
                    h(
                      "span",
                      { className: "seal-small" },
                      item.status === "excluded" && item.exclusionReason
                        ? item.exclusionReason
                        : item.status === "ineligible" &&
                            item.ineligibleReason
                          ? item.ineligibleReason
                          : item.policy.applyWhen,
                    ),
                  isExcludingThis &&
                    item.status !== "excluded" &&
                    h(
                      "div",
                      { className: "seal-stack-sm" },
                      item.status === "bound" &&
                        h(
                          "span",
                          { className: "seal-small seal-muted" },
                          t("mandatoryKbUnbindHint"),
                        ),
                      h(
                        "div",
                        { className: "seal-row" },
                        h("input", {
                          value: excludeReason,
                          maxLength: 300,
                          style: { flex: "1 1 200px", minWidth: 0 },
                          placeholder: t(
                            "mandatoryKbExcludeReasonPlaceholder",
                          ),
                          onChange: (event: any) =>
                            setExcludeReason(String(event.target.value)),
                        }),
                        h(
                          "button",
                          {
                            type: "button",
                            className: "seal-btn-primary seal-btn-sm",
                            disabled:
                              action.busy || !excludeReason.trim(),
                            onClick: () =>
                              void runMandatoryKbAction(
                                "outline_exclude_kb",
                                item.id,
                                excludeReason.trim(),
                                {
                                  unbindFromOutline:
                                    item.status === "bound",
                                },
                              ),
                          },
                          t("mandatoryKbExcludeConfirm"),
                        ),
                        h(
                          "button",
                          {
                            type: "button",
                            className: "seal-btn-ghost seal-btn-sm",
                            disabled: action.busy,
                            onClick: () => {
                              setExcludingKbId(null);
                              setExcludeReason("");
                            },
                          },
                          t("cancelDelete"),
                        ),
                      ),
                    ),
                );
              }),
            ),
          );
        })(),
      h(
        "div",
        { className: "seal-outline-grid" },
        h(
          "aside",
          { className: "seal-outline-nav" },
          h(
            "div",
            { className: "seal-row seal-between" },
            h("h3", null, t("outlineNavTitle")),
            selectedNodeId &&
              h(
                "button",
                {
                  type: "button",
                  className: "seal-btn-ghost seal-btn-sm",
                  onClick: () => setSelectedNodeId(null),
                },
                t("outlineDetailOverview"),
              ),
          ),
          h("input", {
            value: query,
            placeholder: t("outlineSearchPlaceholder"),
            "aria-label": t("outlineSearchPlaceholder"),
            onChange: (e: any) => setQuery(e.target.value),
          }),
          h(
            "div",
            { className: "seal-outline-nav-list" },
            ...navRows.map((row) =>
              h(
                "button",
                {
                  key: row.id,
                  type: "button",
                  className: "seal-outline-nav-item",
                  "aria-current":
                    selectedNodeId === row.id ? "true" : undefined,
                  style: {
                    paddingLeft: `${8 + row.depth * 12}px`,
                    textDecoration: row.included ? "none" : "line-through",
                  },
                  onClick: () => setSelectedNodeId(row.id),
                },
                `${row.number ? `${row.number} ` : ""}${row.title}`,
              ),
            ),
          ),
          h(
            "span",
            { className: "seal-small", style: { marginTop: 2 } },
            `${t("outlineAllVolumesHint")}（${liveView.summary.volumeCount} ${t("outlineVolumes")} · ${liveView.summary.includedNodes} 节）`,
          ),
          h(
            "div",
            { className: "seal-outline-stat-grid" },
            h(
              "div",
              { className: "seal-outline-stat-cell" },
              h("span", { className: "seal-small" }, t("outlineStatChanges")),
              h("strong", null, liveView.summary.changesCount),
            ),
            h(
              "div",
              { className: "seal-outline-stat-cell" },
              h("span", { className: "seal-small" }, t("outlineStatMissing")),
              h("strong", null, liveView.summary.missingMaterials),
            ),
            h(
              "div",
              { className: "seal-outline-stat-cell" },
              h("span", { className: "seal-small" }, t("outlineFilterNeedsReview")),
              h("strong", null, liveView.summary.needsReviewMaterials),
            ),
            h(
              "div",
              { className: "seal-outline-stat-cell" },
              h("span", { className: "seal-small" }, t("outlineStatUncovered")),
              h("strong", null, liveView.summary.uncoveredRequirements),
            ),
          ),
        ),
        h(
          "section",
          { className: "seal-outline-main" },
          h(
            "div",
            { className: "seal-row seal-between" },
            h(
              "div",
              { className: "seal-row" },
              h(
                "h2",
                { style: { margin: 0 } },
                `${volumeName || t("outlineTreeTitle")} · ${filterCounts.all}`,
              ),
              draftOutline.volumes.length > 1 &&
                h(
                  "span",
                  { className: "seal-small" },
                  `${t("outlineAllVolumesHint")} ${liveView.summary.includedNodes}`,
                ),
            ),
            h(
              "button",
              {
                type: "button",
                className: "seal-btn-primary seal-btn-sm",
                onClick: () =>
                  addNodeHelper({ parentId: null, level: 1 }),
              },
              t("outlineAddRoot"),
            ),
          ),
          visibleRows.length === 0
            ? h("p", { className: "seal-muted" }, t("outlineEmptyTreeHint"))
            : visibleRows.map((row) => {
                const isSelected = selectedNodeId === row.id;
                const isLocked = Boolean(
                  row.lockedTemplate && !row.optional,
                );
                const isCollapsed = collapsedSet.has(row.id);
                return h(
                  "article",
                  {
                    key: row.id,
                    className: `seal-outline-row${isSelected ? " seal-outline-row-selected" : ""}${row.included ? "" : " seal-outline-row-excluded"}`,
                    style: { marginLeft: `${row.depth * 18}px` },
                    "data-seal-outline-node": row.id,
                  },
                  h(
                    "div",
                    { className: "seal-outline-row-head" },
                    row.hasChildren && !filteringActive
                      ? h(
                          "button",
                          {
                            type: "button",
                            className: "seal-btn-ghost seal-outline-collapse",
                            "aria-label": row.title,
                            onClick: () =>
                              setCollapsedIds((prev) =>
                                isCollapsed
                                  ? prev.filter((id) => id !== row.id)
                                  : [...prev, row.id],
                              ),
                          },
                          isCollapsed ? "▸" : "▾",
                        )
                      : null,
                    h(
                      "span",
                      { className: "seal-outline-level" },
                      levelLabel(row.level),
                    ),
                    isSelected && !isLocked
                      ? h(
                          "div",
                          {
                            className: "seal-row",
                            style: { flex: "1 1 220px" },
                          },
                          h("input", {
                            value: row.number ?? "",
                            placeholder: t("outlineNodeNumber"),
                            style: { width: 84, flex: "0 0 84px" },
                            onChange: (e: any) =>
                              commitEdit(
                                updateOutlineNode(
                                  draftOutline,
                                  row.id,
                                  {
                                    number: e.target.value || undefined,
                                  },
                                  { updatedAt: nowIso, updatedBy: "human" },
                                ),
                              ),
                          }),
                          h("input", {
                            value:
                              titleDraft?.id === row.id
                                ? titleDraft.value
                                : row.title,
                            style: { flex: "1 1 140px" },
                            onChange: (e: any) => {
                              const nextVal = String(e.target.value);
                              setTitleDraft({ id: row.id, value: nextVal });
                              if (nextVal.trim()) {
                                commitEdit(
                                  updateOutlineNode(
                                    draftOutline,
                                    row.id,
                                    { title: nextVal },
                                    { updatedAt: nowIso, updatedBy: "human" },
                                  ),
                                );
                              }
                            },
                            onBlur: () => setTitleDraft(null),
                          }),
                        )
                      : h(
                          "span",
                          {
                            className: "seal-outline-row-title",
                            style: {
                              textDecoration: row.included
                                ? "none"
                                : "line-through",
                            },
                            onClick: () => setSelectedNodeId(row.id),
                          },
                          `${row.number ? `${row.number} ` : ""}${row.title}`,
                        ),
                    h(
                      "div",
                      {
                        className: "seal-row",
                        onClick: () => setSelectedNodeId(row.id),
                      },
                      !row.included
                        ? h(
                            "span",
                            { className: "seal-badge" },
                            t("outlineFilterExcluded"),
                          )
                          : row.c17Issues.length > 0
                            ? h(
                                "span",
                                { className: "seal-badge seal-badge-error" },
                                `${t("outlineBadgeGap")} (${row.c17Issues.length})`,
                              )
                          : row.resolvedMaterialStatus === "missing"
                            ? h(
                                "span",
                                { className: "seal-badge seal-badge-warn" },
                                t("outlineMatMissing"),
                              )
                            : row.resolvedMaterialStatus === "needs_review"
                              ? h(
                                  "span",
                                  { className: "seal-badge seal-badge-info" },
                                  t("outlineMatNeedsReview"),
                                )
                              : isLocked
                                ? h(
                                    "span",
                                    {
                                      className: "seal-outline-lock-icon",
                                      title: t("outlineLockedTemplate"),
                                    },
                                    "🔒",
                                  )
                                : null,
                    ),
                  ),
                  isSelected &&
                    h(
                      "div",
                      { className: "seal-stack-sm" },
                      h(
                        "div",
                        { className: "seal-row" },
                        h(
                          "button",
                          {
                            type: "button",
                            className: "seal-btn-sm",
                            onClick: () =>
                              addNodeHelper({
                                parentId: row.parentId,
                                level: row.level,
                                afterNodeId: row.id,
                              }),
                          },
                          t("outlineAddSibling"),
                        ),
                        h(
                          "button",
                          {
                            type: "button",
                            className: "seal-btn-sm",
                            disabled: row.level >= 6,
                            onClick: () =>
                              addNodeHelper({
                                parentId: row.id,
                                level: Math.min(6, row.level + 1),
                                afterNodeId: row.id,
                              }),
                          },
                          t("outlineAddChild"),
                        ),
                        h(
                          "button",
                          {
                            type: "button",
                            className: "seal-btn-sm",
                            disabled: !canMoveOutlineNode(
                              draftOutline,
                              row.id,
                              "up",
                            ),
                            onClick: () =>
                              commitEdit(
                                moveOutlineNode(
                                  draftOutline,
                                  row.id,
                                  "up",
                                  { updatedAt: nowIso, updatedBy: "human" },
                                ),
                              ),
                          },
                          "↑",
                        ),
                        h(
                          "button",
                          {
                            type: "button",
                            className: "seal-btn-sm",
                            disabled: !canMoveOutlineNode(
                              draftOutline,
                              row.id,
                              "down",
                            ),
                            onClick: () =>
                              commitEdit(
                                moveOutlineNode(
                                  draftOutline,
                                  row.id,
                                  "down",
                                  { updatedAt: nowIso, updatedBy: "human" },
                                ),
                              ),
                          },
                          "↓",
                        ),
                        h(
                          "button",
                          {
                            type: "button",
                            className: "seal-btn-ghost seal-btn-sm",
                            onClick: () =>
                              setShowMoreActions((prev) => !prev),
                          },
                          `${t("outlineMoreActions")} ${showMoreActions ? "▴" : "▾"}`,
                        ),
                      ),
                      showMoreActions &&
                        h(
                          "div",
                          { className: "seal-row" },
                          h(
                            "button",
                            {
                              type: "button",
                              className: "seal-btn-sm",
                              disabled: !canOutdentOutlineNode(
                                draftOutline,
                                row.id,
                              ),
                              onClick: () =>
                                commitEdit(
                                  outdentOutlineNode(draftOutline, row.id, {
                                    updatedAt: nowIso,
                                    updatedBy: "human",
                                  }),
                                ),
                            },
                            `← ${t("outlineOutdent")}`,
                          ),
                          h(
                            "button",
                            {
                              type: "button",
                              className: "seal-btn-sm",
                              disabled:
                                row.level >= 6 ||
                                !canIndentOutlineNode(draftOutline, row.id),
                              onClick: () =>
                                commitEdit(
                                  indentOutlineNode(draftOutline, row.id, {
                                    updatedAt: nowIso,
                                    updatedBy: "human",
                                  }),
                                ),
                            },
                            `→ ${t("outlineIndent")}`,
                          ),
                          h(
                            "button",
                            {
                              type: "button",
                              className: "seal-btn-sm",
                              disabled: isLocked,
                              onClick: () =>
                                commitEdit(
                                  updateOutlineNode(
                                    draftOutline,
                                    row.id,
                                    { included: !row.included },
                                    { updatedAt: nowIso, updatedBy: "human" },
                                  ),
                                ),
                            },
                            t(
                              row.included
                                ? "outlineSkip"
                                : "outlineInclude",
                            ),
                          ),
                          h(
                            "button",
                            {
                              type: "button",
                              className: "seal-btn-danger seal-btn-sm",
                              disabled: !canDeleteOutlineNode(
                                draftOutline,
                                row.id,
                              ),
                              onClick: () => deleteConfirm.open(row.id),
                            },
                            t("outlineDeleteNode"),
                          ),
                        ),
                      deleteConfirm.targetKey === row.id &&
                        h(
                          "div",
                          { className: "seal-confirm-inline" },
                          h(
                            "span",
                            { className: "seal-confirm-inline-text" },
                            `${t("outlineDeleteConfirm")}（${row.title}）`,
                          ),
                          h(
                            "div",
                            { className: "seal-row" },
                            h(
                              "button",
                              {
                                type: "button",
                                className:
                                  "seal-btn-danger-solid seal-btn-sm",
                                onClick: () => {
                                  deleteConfirm.close();
                                  commitEdit(
                                    deleteOutlineNode(
                                      draftOutline,
                                      row.id,
                                      {
                                        updatedAt: nowIso,
                                        updatedBy: "human",
                                      },
                                    ),
                                  );
                                  setSelectedNodeId(null);
                                },
                              },
                              t("confirmDelete"),
                            ),
                            h(
                              "button",
                              {
                                type: "button",
                                className: "seal-btn-sm",
                                onClick: deleteConfirm.close,
                              },
                              t("cancelDelete"),
                            ),
                          ),
                        ),
                    ),
                );
              }),
        ),
        h(
          "aside",
          { className: "seal-outline-drawer" },
          selectedRow
            ? h(
                React.Fragment,
                null,
                h(
                  "div",
                  { className: "seal-row seal-between" },
                  h(
                    "div",
                    { className: "seal-stack-sm", style: { flex: "1 1 0", minWidth: 0 } },
                    h(
                      "h3",
                      { style: { margin: 0, overflowWrap: "anywhere" } },
                      `${selectedRow.number ? `${selectedRow.number} ` : ""}${selectedRow.title}`,
                    ),
                    h(
                      "div",
                      { className: "seal-row" },
                      h(
                        "span",
                        { className: "seal-badge" },
                        selectedLocked
                          ? `🔒 ${t("outlineLockedTemplate")}`
                          : kindLabel(selectedRow.kind),
                      ),
                      selectedRow.resolvedMaterialStatus === "missing" &&
                        h(
                          "span",
                          { className: "seal-badge seal-badge-warn" },
                          t("outlineMatMissing"),
                        ),
                      selectedRow.resolvedMaterialStatus === "needs_review" &&
                        h(
                          "span",
                          { className: "seal-badge seal-badge-info" },
                          t("outlineMatNeedsReview"),
                        ),
                      selectedRow.resolvedMaterialStatus === "ready" &&
                        h(
                          "span",
                          { className: "seal-badge seal-badge-ok" },
                          t("outlineMatReady"),
                        ),
                    ),
                  ),
                  h(
                    "button",
                    {
                      type: "button",
                      className: "seal-btn-ghost seal-btn-sm",
                      onClick: () => setSelectedNodeId(null),
                    },
                    t("closeDetail"),
                  ),
                ),
                h(
                  "div",
                  { className: "seal-stack-sm seal-divider" },
                  h("h3", null, t("outlineEvidenceSection")),
                  selectedRow.materialNote &&
                    h(
                      "div",
                      { className: "seal-callout seal-callout-warn" },
                      h(
                        "span",
                        { className: "seal-small", style: { color: "var(--dsw-alias-label-primary)" } },
                        selectedRow.materialNote,
                      ),
                    ),
                  ...selectedRow.resolvedEvidence.map((ev) => {
                    const evTitle = ev.title ?? ev.label ?? ev.ref;
                    const vaultId = payload.project.vaultId;
                    const kbEntryKind =
                      ev.kbKind === "material" ? "material" : "record";
                    const kbImageEntries =
                      ev.source === "kb" && vaultId && ev.kbFiles
                        ? ev.kbFiles
                            .map((file, index) => ({ file, index }))
                            .filter(({ file }) =>
                              /\.(png|jpe?g|webp|bmp|tif|tiff|gif|svg)$/i.test(
                                file,
                              ),
                            )
                        : [];
                    const kbThumbUrls = kbImageEntries.map(
                      ({ index }) =>
                        `/api/seal/kb-file?${new URLSearchParams({
                          vaultId: vaultId!,
                          kind: kbEntryKind,
                          id: ev.ref,
                          index: String(index),
                        })}`,
                    );
                    const kbOriginalIndex =
                      ev.source === "kb" && ev.kbFiles && ev.kbFiles.length > 0
                        ? (() => {
                            const nonImage = ev.kbFiles.findIndex(
                              (file) =>
                                !/\.(png|jpe?g|webp|bmp|tif|tiff|gif|svg)$/i.test(
                                  file,
                                ),
                            );
                            return nonImage >= 0 ? nonImage : 0;
                          })()
                        : -1;
                    const materialHref =
                      ev.source === "material"
                        ? `/api/seal/file?${new URLSearchParams({ projectId: props.projectId, material: ev.ref })}`
                        : ev.source === "kb" && vaultId && kbOriginalIndex >= 0
                          ? `/api/seal/kb-file?${new URLSearchParams({
                              vaultId,
                              kind: kbEntryKind,
                              id: ev.ref,
                              index: String(kbOriginalIndex),
                            })}`
                          : "";
                    const materialThumbUrls =
                      ev.source === "material"
                        ? ev.renderedPages && ev.renderedPages.length > 0
                          ? ev.renderedPages.map(
                              (page) =>
                                `/api/seal/file?${new URLSearchParams({ projectId: props.projectId, material: page })}`,
                            )
                          : /\.(png|jpe?g|webp|bmp|tif|tiff|gif|svg)$/i.test(
                                ev.ref,
                              )
                            ? [materialHref]
                            : []
                        : [];
                    const thumbUrls =
                      ev.source === "kb"
                        ? kbThumbUrls
                        : materialThumbUrls;
                    const kbFacts = [
                      ev.kbHolder,
                      ev.kbValidUntil
                        ? `有效期 ${ev.kbValidUntil}`
                        : null,
                      ev.kbNumber ? `编号 ${ev.kbNumber}` : null,
                    ].filter(Boolean);
                    const needsHumanVerify =
                      ev.source === "kb" &&
                      ev.kbKind !== "material" &&
                      ev.kbVerified === false &&
                      Boolean(ev.kbRevision);
                    const kbInvalidLabel =
                      ev.kbValidity === "expired"
                        ? `${t("outlineKbExpired")}${ev.kbValidUntil ? ` (${ev.kbValidUntil})` : ""}`
                        : ev.kbSubject === "forbidden"
                          ? t("outlineKbForbidden")
                          : ev.kbSubject === "mismatch"
                            ? t("outlineKbMismatch")
                            : t("outlineMatMissing");
                    const isPromotingThis =
                      ev.source === "material" &&
                      promotingRef === ev.ref;
                    return h(
                      "div",
                      {
                        key: `${ev.source}:${ev.ref}`,
                        className: "seal-card-compact seal-stack-sm",
                      },
                      h(
                        "div",
                        { className: "seal-row seal-between" },
                        h(
                          "strong",
                          {
                            className: "seal-small",
                            style: {
                              color: "var(--dsw-alias-label-primary)",
                            },
                          },
                          evTitle,
                        ),
                        h(
                          "button",
                          {
                            type: "button",
                            className: "seal-btn-ghost seal-btn-sm",
                            onClick: () =>
                              commitEdit(
                                unbindEvidenceFromNode(
                                  draftOutline,
                                  selectedRow.id,
                                  ev.source,
                                  ev.ref,
                                  { updatedAt: nowIso, updatedBy: "human" },
                                ),
                              ),
                          },
                          t("outlineUnbind"),
                        ),
                      ),
                      h(
                        "div",
                        { className: "seal-row" },
                        h(
                          "span",
                          { className: "seal-badge" },
                          ev.source === "kb"
                            ? ev.kbKind === "material"
                              ? t("outlineKbMaterialTag")
                              : t("outlineKbSourceTag")
                            : t("outlineLocalSourceTag"),
                        ),
                        h(
                          "span",
                          {
                            className: `seal-badge ${ev.status === "ready" ? "seal-badge-ok" : ev.status === "unverified" ? "seal-badge-info" : "seal-badge-error"}`,
                          },
                          ev.source === "kb"
                            ? ev.kbKind === "material"
                              ? t("outlineMatReady")
                              : ev.status === "ready"
                                ? t("verified")
                                : ev.status === "invalid"
                                  ? kbInvalidLabel
                                  : ev.kbVerified
                                    ? t("outlineKbMissingMetaHint")
                                    : ev.status === "unverified"
                                      ? t("unverified")
                                      : t("outlineMatMissing")
                            : ev.status === "ready"
                              ? t("outlineMatReady")
                              : t("outlineMatMissing"),
                        ),
                        thumbUrls.length > 1 &&
                          h(
                            "span",
                            { className: "seal-small" },
                            `${t("outlinePdfPagesCount")} ${thumbUrls.length} 页`,
                          ),
                        materialHref &&
                          h(
                            "a",
                            {
                              className: "seal-link seal-small",
                              href: materialHref,
                              target: "_blank",
                              rel: "noreferrer",
                            },
                            t("outlinePreviewFile"),
                          ),
                      ),
                      kbFacts.length > 0 &&
                        h(
                          "span",
                          { className: "seal-small" },
                          kbFacts.join(" · "),
                        ),
                      thumbUrls.length > 0
                        ? h(
                            "div",
                            { className: "seal-outline-thumbs" },
                            ...thumbUrls.slice(0, 4).map((url, idx) =>
                              h(
                                "button",
                                {
                                  key: url,
                                  type: "button",
                                  className: "seal-outline-thumb-btn",
                                  title: t("outlineClickToZoom"),
                                  onClick: () =>
                                    setLightbox({
                                      title: evTitle,
                                      images: thumbUrls,
                                      index: idx,
                                      rawHref: materialHref || url,
                                    }),
                                },
                                h("img", {
                                  src: url,
                                  className: "seal-outline-preview-thumb",
                                  alt: `${evTitle} · ${idx + 1}`,
                                }),
                              ),
                            ),
                          )
                        : ev.source === "kb" &&
                          h(
                            "span",
                            { className: "seal-small" },
                            t("outlineNoImagePreview"),
                          ),
                      ev.source === "kb" &&
                        ev.status === "invalid" &&
                        ev.kbSubject === "mismatch" &&
                        h(
                          "span",
                          { className: "seal-small" },
                          t("outlineKbMismatchHint"),
                        ),
                      needsHumanVerify &&
                        h(
                          "div",
                          { className: "seal-outline-verify-bar" },
                          h(
                            "span",
                            { className: "seal-small" },
                            t("outlineKbUnverifiedHint"),
                          ),
                          h(
                            "button",
                            {
                              type: "button",
                              className: "seal-btn-primary seal-btn-sm",
                              disabled: action.busy,
                              onClick: () =>
                                void handleVerifyKbRecord(
                                  ev.ref,
                                  ev.kbRevision!,
                                ),
                            },
                            t("outlineKbVerifyBtn"),
                          ),
                        ),
                      ev.source === "material" &&
                        canSyncToKb &&
                        ev.status === "ready" &&
                        (!isPromotingThis
                          ? h(
                              "button",
                              {
                                type: "button",
                                className: "seal-btn-sm",
                                disabled: action.busy,
                                onClick: () => {
                                  setPromotingRef(ev.ref);
                                  setPromoteTitle(
                                    ev.label || selectedRow.title,
                                  );
                                  setPromoteType("资质证书");
                                  setPromoteValidUntil("");
                                },
                              },
                              t("outlinePromoteToKbBtn"),
                            )
                          : h(
                              "div",
                              { className: "seal-outline-kb-form" },
                              h(
                                "label",
                                null,
                                t("outlineSaveToKbTitle"),
                                h("input", {
                                  value: promoteTitle,
                                  onChange: (e: any) =>
                                    setPromoteTitle(e.target.value),
                                }),
                              ),
                              h(
                                "div",
                                { className: "seal-grid-2" },
                                h(
                                  "label",
                                  null,
                                  t("outlineSaveToKbType"),
                                  h(
                                    "select",
                                    {
                                      value: promoteType,
                                      onChange: (e: any) =>
                                        setPromoteType(e.target.value),
                                    },
                                    ...kbTypeOptions.map((opt) =>
                                      h(
                                        "option",
                                        { key: opt, value: opt },
                                        opt,
                                      ),
                                    ),
                                  ),
                                ),
                                h(
                                  "label",
                                  null,
                                  t("outlineSaveToKbValidUntil"),
                                  h("input", {
                                    value: promoteValidUntil,
                                    placeholder: t(
                                      "outlineSaveToKbValidUntilPlaceholder",
                                    ),
                                    onChange: (e: any) =>
                                      setPromoteValidUntil(
                                        e.target.value,
                                      ),
                                  }),
                                ),
                              ),
                              h(
                                "div",
                                { className: "seal-row" },
                                h(
                                  "button",
                                  {
                                    type: "button",
                                    className:
                                      "seal-btn-primary seal-btn-sm",
                                    disabled: action.busy,
                                    onClick: () =>
                                      void handlePromoteMaterialToKb(
                                        selectedRow.id,
                                        ev.ref,
                                        evTitle,
                                      ),
                                  },
                                  t("outlinePromoteToKbBtn"),
                                ),
                                h(
                                  "button",
                                  {
                                    type: "button",
                                    className: "seal-btn-ghost seal-btn-sm",
                                    disabled: action.busy,
                                    onClick: () => setPromotingRef(null),
                                  },
                                  t("cancelDelete"),
                                ),
                              ),
                            )),
                    );
                  }),
                  activeKbRecords.length > 0 &&
                    h(
                      "div",
                      { className: "seal-row" },
                      h(
                        "select",
                        {
                          value: selectedKbId,
                          style: { flex: "1 1 0", minWidth: 0 },
                          "aria-label": t("outlineBindKbLabel"),
                          onChange: (e: any) =>
                            setSelectedKbId(e.target.value),
                        },
                        h("option", { value: "" }, t("outlineSelectKbOption")),
                        ...activeKbRecords.map((rec) => {
                          const policyTags = [
                            rec.policy?.inclusion === "always"
                              ? t("badgeAlways")
                              : "",
                            rec.kbKind === "material" &&
                            rec.policy?.reuseMode === "verbatim"
                              ? t("badgeVerbatim")
                              : "",
                          ]
                            .filter(Boolean)
                            .join("·");
                          const policySuffix = policyTags
                            ? ` [${policyTags}]`
                            : "";
                          return h(
                            "option",
                            { key: rec.id, value: rec.id },
                            rec.kbKind === "material"
                              ? `[${t("outlineKbMaterialTag")}] ${rec.title ?? rec.id}${rec.type ? ` (${rec.type})` : ""}${policySuffix}`
                              : `${rec.title ?? rec.id}${rec.type ? ` (${rec.type})` : ""} · ${t(rec.verified ? "verified" : "unverified")}${policySuffix}`,
                          );
                        }),
                      ),
                      h(
                        "button",
                        {
                          type: "button",
                          className: "seal-btn-sm",
                          disabled: !selectedKbId,
                          onClick: () => {
                            const rec = activeKbRecords.find(
                              (r) => r.id === selectedKbId,
                            );
                            if (!rec) return;
                            commitEdit(
                              bindEvidenceToNode(
                                draftOutline,
                                selectedRow.id,
                                {
                                  source: "kb",
                                  ref: rec.id,
                                  ...(rec.title
                                    ? { label: rec.title }
                                    : {}),
                                },
                                { updatedAt: nowIso, updatedBy: "human" },
                              ),
                            );
                            setSelectedKbId("");
                          },
                        },
                        t("outlineBindKbBtn"),
                      ),
                    ),
                  h(
                    "div",
                    { className: "seal-stack-sm" },
                    h(FilePicker, {
                      label: t("outlineUploadHint"),
                      accept:
                        ".png,.jpg,.jpeg,.webp,.bmp,.tif,.tiff,.gif,.pdf,.docx,.txt,.md",
                      allowAny: true,
                      onFiles: (
                        files: Array<{ path: string; name: string }>,
                      ) => {
                        setUploadFiles(files);
                        if (files.length > 0 && !kbUploadTitle.trim()) {
                          setKbUploadTitle(selectedRow.title);
                        }
                      },
                    }),
                    uploadFiles.length > 0 &&
                      h(
                        "div",
                        { className: "seal-stack-sm" },
                        h(rt.SelectedFileChips, {
                          files: uploadFiles,
                          onRemove: (idx: number) =>
                            setUploadFiles((prev) =>
                              prev.filter((_, i) => i !== idx),
                            ),
                        }),
                        canSyncToKb &&
                          h(
                            "div",
                            { className: "seal-outline-kb-form" },
                            h(
                              "label",
                              { className: "seal-inline-check" },
                              h("input", {
                                type: "checkbox",
                                checked: saveToKb,
                                onChange: (e: any) =>
                                  setSaveToKb(Boolean(e.target.checked)),
                              }),
                              h(
                                "span",
                                { className: "seal-small", style: { color: "var(--dsw-alias-label-primary)" } },
                                t("outlineSaveToKbToggle"),
                              ),
                            ),
                            h(
                              "span",
                              { className: "seal-small" },
                              t("outlineSaveToKbHint"),
                            ),
                            saveToKb &&
                              h(
                                React.Fragment,
                                null,
                                h(
                                  "label",
                                  null,
                                  t("outlineSaveToKbTitle"),
                                  h("input", {
                                    value: kbUploadTitle,
                                    placeholder: selectedRow.title,
                                    onChange: (e: any) =>
                                      setKbUploadTitle(e.target.value),
                                  }),
                                ),
                                h(
                                  "div",
                                  { className: "seal-grid-2" },
                                  h(
                                    "label",
                                    null,
                                    t("outlineSaveToKbType"),
                                    h(
                                      "select",
                                      {
                                        value: kbUploadType,
                                        onChange: (e: any) =>
                                          setKbUploadType(e.target.value),
                                      },
                                      ...kbTypeOptions.map((opt) =>
                                        h(
                                          "option",
                                          { key: opt, value: opt },
                                          opt,
                                        ),
                                      ),
                                    ),
                                  ),
                                  h(
                                    "label",
                                    null,
                                    t("outlineSaveToKbValidUntil"),
                                    h("input", {
                                      value: kbUploadValidUntil,
                                      placeholder: t(
                                        "outlineSaveToKbValidUntilPlaceholder",
                                      ),
                                      onChange: (e: any) =>
                                        setKbUploadValidUntil(
                                          e.target.value,
                                        ),
                                    }),
                                  ),
                                ),
                              ),
                          ),
                        h(
                          "button",
                          {
                            type: "button",
                            className: "seal-btn-primary seal-btn-sm",
                            disabled: action.busy,
                            onClick: () =>
                              void handleUploadMaterial(
                                selectedRow.id,
                                selectedRow.title,
                              ),
                          },
                          t(
                            canSyncToKb && saveToKb
                              ? "outlineUploadAndSaveKbBtn"
                              : "outlineUploadBtn",
                          ),
                        ),
                      ),
                  ),
                ),
                h(
                  "div",
                  { className: "seal-stack-sm seal-divider" },
                  h(
                    "div",
                    { className: "seal-row seal-between" },
                    h("h3", null, t("outlineReqsSection")),
                    allRequirements.length > 0 &&
                      h(
                        "button",
                        {
                          type: "button",
                          className: "seal-btn-ghost seal-btn-sm",
                          onClick: () =>
                            setReqPickerOpen((prev) => !prev),
                        },
                        `${t("outlineReqsAdjust")} (${selectedRow.requirementIds?.length ?? 0}/${allRequirements.length}) ${reqPickerOpen ? "▴" : "▾"}`,
                      ),
                  ),
                  selectedRow.resolvedRequirements.length === 0
                    ? h(
                        "p",
                        { className: "seal-small" },
                        allRequirements.length === 0
                          ? t("outlineReqsNone")
                          : t("outlineReqsEmptyNode"),
                      )
                    : h(
                        "div",
                        { className: "seal-stack-sm" },
                        ...selectedRow.resolvedRequirements.map((req) =>
                          h(
                            "div",
                            {
                              key: req.id,
                              className: "seal-outline-req-chip",
                            },
                            h(
                              "div",
                              { className: "seal-row seal-between" },
                              h(
                                "div",
                                { className: "seal-row" },
                                h(
                                  "strong",
                                  { className: "seal-small" },
                                  req.id,
                                ),
                                req.mustRespond &&
                                  h(
                                    "span",
                                    { className: "seal-badge" },
                                    t("mustRespond"),
                                  ),
                              ),
                              h(
                                "button",
                                {
                                  type: "button",
                                  className: "seal-btn-ghost seal-btn-sm",
                                  "aria-label": `${t("outlineUnbind")} ${req.id}`,
                                  onClick: () =>
                                    commitEdit(
                                      updateOutlineNode(
                                        draftOutline,
                                        selectedRow.id,
                                        {
                                          requirementIds: (
                                            selectedRow.requirementIds ??
                                            []
                                          ).filter((id) => id !== req.id),
                                        },
                                        {
                                          updatedAt: nowIso,
                                          updatedBy: "human",
                                        },
                                      ),
                                    ),
                                },
                                "×",
                              ),
                            ),
                            h(
                              "span",
                              { className: "seal-small" },
                              req.text,
                            ),
                          ),
                        ),
                      ),
                  reqPickerOpen &&
                    allRequirements.length > 0 &&
                    h(
                      "div",
                      { className: "seal-stack-sm" },
                      h("input", {
                        value: reqSearch,
                        placeholder: t("outlineReqsSearchPlaceholder"),
                        onChange: (e: any) =>
                          setReqSearch(e.target.value),
                      }),
                      h(
                        "div",
                        { className: "seal-outline-req-list" },
                        ...allRequirements
                          .filter((req) => {
                            const q = reqSearch.trim().toLowerCase();
                            if (!q) return true;
                            return (
                              req.id.toLowerCase().includes(q) ||
                              req.text.toLowerCase().includes(q)
                            );
                          })
                          .sort((a, b) => {
                            const aChecked = Number(
                              (selectedRow.requirementIds ?? []).includes(
                                a.id,
                              ),
                            );
                            const bChecked = Number(
                              (selectedRow.requirementIds ?? []).includes(
                                b.id,
                              ),
                            );
                            if (aChecked !== bChecked)
                              return bChecked - aChecked;
                            return (
                              Number(b.mustRespond) -
                              Number(a.mustRespond)
                            );
                          })
                          .map((req) => {
                            const checked = (
                              selectedRow.requirementIds ?? []
                            ).includes(req.id);
                            const uncovered =
                              req.mustRespond &&
                              !coveredReqIds.has(req.id);
                            return h(
                              "label",
                              {
                                key: req.id,
                                className: "seal-outline-req-item",
                              },
                              h("input", {
                                type: "checkbox",
                                checked,
                                onChange: () => {
                                  const current =
                                    selectedRow.requirementIds ?? [];
                                  const nextIds = checked
                                    ? current.filter(
                                        (id) => id !== req.id,
                                      )
                                    : [...current, req.id];
                                  commitEdit(
                                    updateOutlineNode(
                                      draftOutline,
                                      selectedRow.id,
                                      { requirementIds: nextIds },
                                      {
                                        updatedAt: nowIso,
                                        updatedBy: "human",
                                      },
                                    ),
                                  );
                                },
                              }),
                              h(
                                "div",
                                {
                                  className: "seal-stack-sm",
                                  style: { flex: "1 1 0", minWidth: 0 },
                                },
                                h(
                                  "div",
                                  { className: "seal-row" },
                                  h(
                                    "strong",
                                    { className: "seal-small" },
                                    req.id,
                                  ),
                                  req.mustRespond &&
                                    h(
                                      "span",
                                      { className: "seal-badge" },
                                      t("mustRespond"),
                                    ),
                                  uncovered &&
                                    h(
                                      "span",
                                      {
                                        className:
                                          "seal-badge seal-badge-warn",
                                      },
                                      t("outlineReqUncoveredTag"),
                                    ),
                                ),
                                h(
                                  "span",
                                  { className: "seal-small" },
                                  req.text,
                                ),
                              ),
                            );
                          }),
                      ),
                    ),
                ),
                h(
                  "div",
                  { className: "seal-stack-sm seal-divider" },
                  h(
                    "label",
                    null,
                    t("outlineNodeNote"),
                    h("textarea", {
                      rows: 2,
                      value: selectedRow.note ?? "",
                      placeholder: t("outlineNodeNotePlaceholder"),
                      onChange: (e: any) =>
                        commitEdit(
                          updateOutlineNode(
                            draftOutline,
                            selectedRow.id,
                            { note: e.target.value || undefined },
                            { updatedAt: nowIso, updatedBy: "human" },
                          ),
                        ),
                    }),
                  ),
                  payload.binding?.sessionId &&
                    h(
                      "div",
                      { className: "seal-stack-sm" },
                      h("textarea", {
                        rows: 2,
                        value: aiInstruction,
                        placeholder: t("outlineAiPlaceholder"),
                        onChange: (e: any) =>
                          setAiInstruction(e.target.value),
                      }),
                      h(
                        "button",
                        {
                          type: "button",
                          className: "seal-btn-sm",
                          disabled:
                            action.busy || !aiInstruction.trim(),
                          onClick: () =>
                            action.run(async () => {
                              const prompt = buildOutlineRevisionPrompt(
                                { name: payload.project.name },
                                selectedRow,
                                aiInstruction,
                              );
                              await send(
                                payload.binding!.sessionId!,
                                prompt,
                              );
                              setAiInstruction("");
                            }, t("sent")),
                        },
                        t("outlineAiSendBtn"),
                      ),
                    ),
                ),
                h(
                  "details",
                  { className: "seal-outline-details" },
                  h("summary", null, t("outlineMoreSettings")),
                  h(
                    "div",
                    { className: "seal-stack-sm" },
                    h(
                      "label",
                      null,
                      t("outlineNodeKind"),
                      h(
                        "select",
                        {
                          value: selectedRow.kind,
                          disabled: selectedLocked,
                          onChange: (e: any) =>
                            commitEdit(
                              updateOutlineNode(
                                draftOutline,
                                selectedRow.id,
                                {
                                  kind: e.target
                                    .value as OutlineNodeKind,
                                },
                                {
                                  updatedAt: nowIso,
                                  updatedBy: "human",
                                },
                              ),
                            ),
                        },
                        h(
                          "option",
                          { value: "template" },
                          t("outlineKindTemplate"),
                        ),
                        h(
                          "option",
                          { value: "authored" },
                          t("outlineKindAuthored"),
                        ),
                        h(
                          "option",
                          { value: "attachment" },
                          t("outlineKindAttachment"),
                        ),
                      ),
                    ),
                    selectedRow.kind === "template" &&
                      h(
                        "label",
                        { className: "seal-inline-check" },
                        h("input", {
                          type: "checkbox",
                          checked: Boolean(selectedRow.optional),
                          disabled: selectedLocked,
                          onChange: (e: any) =>
                            commitEdit(
                              updateOutlineNode(
                                draftOutline,
                                selectedRow.id,
                                { optional: Boolean(e.target.checked) },
                                {
                                  updatedAt: nowIso,
                                  updatedBy: "human",
                                },
                              ),
                            ),
                        }),
                        h(
                          "span",
                          { className: "seal-small" },
                          t("outlineNodeOptional"),
                        ),
                      ),
                    h(
                      "label",
                      { className: "seal-inline-check" },
                      h("input", {
                        type: "checkbox",
                        checked: Boolean(selectedRow.materialMissing),
                        onChange: (e: any) =>
                          commitEdit(
                            updateOutlineNode(
                              draftOutline,
                              selectedRow.id,
                              {
                                materialMissing: Boolean(
                                  e.target.checked,
                                ),
                              },
                              { updatedAt: nowIso, updatedBy: "human" },
                            ),
                          ),
                      }),
                      h(
                        "span",
                        { className: "seal-small" },
                        t("outlineMaterialMissingLabel"),
                      ),
                    ),
                    h(
                      "label",
                      null,
                      t("outlineMaterialNoteLabel"),
                      h("input", {
                        value: selectedRow.materialNote ?? "",
                        placeholder: t("outlineMaterialNotePlaceholder"),
                        onChange: (e: any) =>
                          commitEdit(
                            updateOutlineNode(
                              draftOutline,
                              selectedRow.id,
                              {
                                materialNote:
                                  e.target.value || undefined,
                              },
                              { updatedAt: nowIso, updatedBy: "human" },
                            ),
                          ),
                      }),
                    ),
                  ),
                ),
              )
            : h(
                React.Fragment,
                null,
                h("h3", null, t("outlineDetailOverview")),
                h("h4", { style: { margin: "4px 0" } }, t("outlineMissingOverviewTitle")),
                missingRows.length === 0
                  ? h("p", { className: "seal-small" }, t("noIssues"))
                  : missingRows.map((row) =>
                      h(
                        "button",
                        {
                          key: row.id,
                          type: "button",
                          className: "seal-btn-sm",
                          style: { justifyContent: "space-between" },
                          onClick: () => {
                            setActiveVolume(row.volume);
                            setSelectedNodeId(row.id);
                          },
                        },
                        h("span", null, row.title),
                        h(
                          "span",
                          { className: "seal-badge seal-badge-warn" },
                          t("outlineMatMissing"),
                        ),
                      ),
                    ),
                h(
                  "h4",
                  { style: { margin: "8px 0 4px" } },
                  t("outlineUncoveredOverviewTitle"),
                ),
                liveView.uncoveredRequirementList.length === 0
                  ? h("p", { className: "seal-small" }, t("noIssues"))
                  : liveView.uncoveredRequirementList.map((req) =>
                      h(
                        "div",
                        {
                          key: req.id,
                          className: "seal-card-compact seal-stack-sm",
                        },
                        h("strong", { className: "seal-small" }, `${req.id} · ${req.kind}`),
                        h("span", { className: "seal-small" }, req.text),
                        h(
                          "button",
                          {
                            type: "button",
                            className: "seal-btn-sm",
                            onClick: () =>
                              addNodeHelper({
                                parentId: null,
                                level: 1,
                                title: req.text.slice(0, 40),
                                kind: "authored",
                                requirementIds: [req.id],
                              }),
                          },
                          t("outlineAddResponseSection"),
                        ),
                      ),
                    ),
                h(
                  "div",
                  { className: "seal-stack-sm seal-divider" },
                  h("h3", null, t("outlineAiSection")),
                  !payload.binding?.sessionId
                    ? h(
                        "p",
                        { className: "seal-small" },
                        t("outlineNoSessionHint"),
                      )
                    : h(
                        React.Fragment,
                        null,
                        h("textarea", {
                          value: aiInstruction,
                          placeholder: t("outlineAiGlobalPlaceholder"),
                          onChange: (e: any) =>
                            setAiInstruction(e.target.value),
                        }),
                        h(
                          "button",
                          {
                            type: "button",
                            className: "seal-btn-sm",
                            disabled:
                              action.busy || !aiInstruction.trim(),
                            onClick: () =>
                              action.run(async () => {
                                const prompt = buildOutlineRevisionPrompt(
                                  { name: payload.project.name },
                                  null,
                                  aiInstruction,
                                );
                                await send(
                                  payload.binding!.sessionId!,
                                  prompt,
                                );
                                setAiInstruction("");
                              }, t("sent")),
                          },
                          t("outlineAiSendBtn"),
                        ),
                      ),
                ),
              ),
        ),
      ),
      lightbox &&
        h(
          "div",
          {
            className: "seal-lightbox-backdrop",
            role: "dialog",
            "aria-modal": "true",
            onClick: () => setLightbox(null),
          },
          h(
            "div",
            {
              className: "seal-lightbox-dialog",
              onClick: (e: any) => e.stopPropagation(),
            },
            h(
              "div",
              { className: "seal-row seal-between" },
              h(
                "div",
                { className: "seal-row" },
                h("strong", null, lightbox.title),
                lightbox.images.length > 1 &&
                  h(
                    "span",
                    { className: "seal-small" },
                    `${lightbox.index + 1} / ${lightbox.images.length}`,
                  ),
              ),
              h(
                "div",
                { className: "seal-row" },
                lightbox.images.length > 1 &&
                  h(
                    "button",
                    {
                      type: "button",
                      className: "seal-btn-sm",
                      disabled: lightbox.index === 0,
                      onClick: () =>
                        setLightbox((prev) =>
                          prev
                            ? {
                                ...prev,
                                index: Math.max(0, prev.index - 1),
                              }
                            : null,
                        ),
                    },
                    t("previous"),
                  ),
                lightbox.images.length > 1 &&
                  h(
                    "button",
                    {
                      type: "button",
                      className: "seal-btn-sm",
                      disabled:
                        lightbox.index >= lightbox.images.length - 1,
                      onClick: () =>
                        setLightbox((prev) =>
                          prev
                            ? {
                                ...prev,
                                index: Math.min(
                                  prev.images.length - 1,
                                  prev.index + 1,
                                ),
                              }
                            : null,
                        ),
                    },
                    t("next"),
                  ),
                lightbox.rawHref &&
                  h(
                    "a",
                    {
                      className: "seal-link seal-btn-sm",
                      href: lightbox.rawHref,
                      target: "_blank",
                      rel: "noreferrer",
                    },
                    t("outlineLightboxOpenRaw"),
                  ),
                h(
                  "button",
                  {
                    type: "button",
                    className: "seal-btn-sm",
                    onClick: () => setLightbox(null),
                  },
                  t("outlineLightboxClose"),
                ),
              ),
            ),
            h(
              "div",
              { className: "seal-lightbox-body" },
              h("img", {
                src: lightbox.images[lightbox.index],
                className: "seal-lightbox-img",
                alt: lightbox.title,
              }),
            ),
          ),
        ),
    );
  }


  return OutlineEditor;
}
